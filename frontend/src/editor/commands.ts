// Commands: pure (state) -> Transaction | null. The keymap, the IME proxy, and
// (later) toolbar buttons all dispatch through these.

import { hasRtlChars } from "../layout/bidi";
import type { Block, CellBorder, CellBorders, CharStyle, EquationBlock, FieldDef, FieldSpec, ImageBlock, MathEquation, ParaStyle, Paragraph, Run, RowProps, SdtProps, SectionBreakType, SdtType, ShapeBlock, ShapeGroupChild, ShapePreset, ShapeTextBody, TableBlock, TableCell, TableRow, TableStyle, TocOptions, TocSwitches, Watermark } from "@cw/shared";
import { bakeTableStyleRows, isUkrainian, DEFAULT_TBL_LOOK, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE } from "@cw/shared";
import { buildTocParagraphs, contentsUpdate, isContentsEntry, keepTocBreaks, sameContent, buildTocInstruction, buildInstruction, evaluateField, applyOps, isDerivedField, isMergeField, resolveReferences } from "@cw/shared";
import type { BookmarkRange, DocPosition, DocSelection, GridRect, GridSlot } from "@cw/shared";
import { insertedSpacing, isCollapsed, BAND_CONTAINERS } from "@cw/shared";
import type { Container, ImagePropsPatch, Op, SectionGeometry, ShapePropsPatch, TablePropsPatch } from "@cw/shared";
import { applyOp, sliceRuns, applyStylePatchToRuns, mapTextInRuns, splitRunsAt, normalizeRuns, ptToPx, pxToPt, containerOf, containerBlocks, containerListOf, locateImage, locateEquation, locateShape, locateBlock, tableById, freshId } from "@cw/shared";
import { inSdt, innermostSdtId, isFormField, pushSdt, removeSdt, ancestryThrough, filledSdtStyle, FORM_BLANK, holdsEmptySdt } from "@cw/shared";
import { buildTableGrid, cellsInRect, effectiveFractions, PLAIN_LINK, gridOriginOfCell, lineOpFor, linesOf, mergeRows, normalizeRect, rebuildRows, unmergeRows, withTableLines } from "@cw/shared";
import type { CellSelection } from "./state";
import {
  blockById,
  blockIndexOf,
  bodyParagraphs,
  isCounted,
  noteRefsIn,
  numberOps,
  isHiddenParagraph,
  isInCell,
  locateParagraph,
  paragraphsOf,
  prevGrapheme,
  nextGrapheme,
  noteOf,
  styleAtRuns,
  styleOfCharAt,
  typingStyleAt,
  textOfBlock,
  textOfRuns,
  keepTokens,
  TOKEN,
  tokensIn,
  words,
} from "@cw/shared";
import type { DocFragment } from "../input/clipboard";
import { deletePageGroupOps, pinPageBreakBeforeOps, reorderPageGroupsOps } from "../layout/pageGroups";
import { JC_MAP, UNDERLINE_STYLE_MAP } from "../import/docx/attributeValues";
import { EQUATION_DISPLAY_PX } from "../layout/math/equationLayout";
import { struckIn, unstruck } from "../review/struck";
import { agreedDocument, type Command, type EditorState, type OnlyInText, type Transaction, type TransactionOrigin } from "./state";
import { columnsOf, holdsOnlyBreak, insertBreakOps, joinedBreakOps, removeBreakOps, secondHalf, sectionGeometryAt, setGeometryOps, setRangeGeometryOps, splitBreakOps, type ColumnPreset } from "./sectionOps";

export const caret = (blockId: string, offset: number): DocSelection => ({
  anchor: { blockId, offset },
  focus: { blockId, offset },
});

// Block/cell ids come from the shared, siteId-namespaced generator so two
// collaborating clients never mint the same id (see shared/ids). The frontend
// configures the siteId at startup (configureIds in main.ts).
const freshBlockId = (): string => freshId();

// ---------------------------------------------------------------------------
// Bookmarks (name → range; managed from the Bookmarks panel)

/** Create or move a bookmark to cover the current selection (or caret = a point
 *  bookmark). Names are unique; re-adding an existing name moves it. */
export function addBookmarkCmd(name: string): Command {
  return (state) => {
    const sel = state.selection;
    if (!sel || name.trim().length === 0) return null;
    const [from, to] = orderedRange(state, sel);
    const range: BookmarkRange = { start: from, end: to };
    return tr([{ type: "setBookmark", name, range }], sel, "command");
  };
}

export function removeBookmarkCmd(name: string): Command {
  return (state) => {
    if (!state.doc.bookmarks?.[name]) return null;
    return tr([{ type: "setBookmark", name, range: null }], state.selection, "command");
  };
}

/** Rename a bookmark, preserving its range (delete old + set new, one undo step). */
export function renameBookmarkCmd(oldName: string, newName: string): Command {
  return (state) => {
    const range = state.doc.bookmarks?.[oldName];
    if (!range || newName.trim().length === 0 || newName === oldName || state.doc.bookmarks?.[newName]) return null;
    return tr(
      [
        { type: "setBookmark", name: oldName, range: null },
        { type: "setBookmark", name: newName, range },
      ],
      state.selection,
      "command",
    );
  };
}

/** Order a selection by document position (model order, no layout needed). */
export function orderedRange(state: EditorState, sel: DocSelection): [DocPosition, DocPosition] {
  const ai = blockIndexOf(state.doc, sel.anchor.blockId);
  const fi = blockIndexOf(state.doc, sel.focus.blockId);
  if (ai < fi || (ai === fi && sel.anchor.offset <= sel.focus.offset)) {
    return [sel.anchor, sel.focus];
  }
  return [sel.focus, sel.anchor];
}

/** Is the text of this field worked out (references.ts), different in each letter (a merge
 *  field) or written by another program (Zotero, or Word itself: AUTHOR)? Then it is one piece for typing: what is typed into it would be lost. */
const isOnePiece = (def: FieldDef | undefined): boolean => isDerivedField(def?.spec) || isMergeField(def) || (def?.kind === "builtin" && !def.spec);

/** The field of that kind a place is inside of, a page number, or the number of a note. */
function wholeFieldAround(doc: EditorState["doc"], at: DocPosition): { start: number; end: number } | null {
  const p = blockById(doc, at.blockId);
  const runs = p?.runs ?? [];
  const token = p && tokensIn(doc, p).find((t) => t.start < at.offset && at.offset < t.end);
  if (token) return token;
  const note = at.offset > 0 ? noteOf(styleOfCharAt(runs, at.offset)) : undefined;
  if (note !== undefined && note === noteOf(styleOfCharAt(runs, at.offset - 1))) {
    let [start, end] = [at.offset - 1, at.offset + 1];
    while (start > 0 && noteOf(styleOfCharAt(runs, start - 1)) === note) start--;
    while (noteOf(styleOfCharAt(runs, end)) === note) end++;
    return { start, end };
  }
  const id = at.offset > 0 ? styleOfCharAt(runs, at.offset)?.fieldId : undefined;
  if (id === undefined || styleOfCharAt(runs, at.offset - 1)?.fieldId !== id || !isOnePiece(doc.fields?.[id])) return null;
  const range = findFieldRanges(doc, id).find((r) => r.blockId === at.blockId && r.start < at.offset && at.offset < r.end);
  return range ?? null;
}

/** A place in a list of blocks that isn't the text, a header or a footer itself: those of a
 *  cell, a text box or a note. */
interface Inner {
  blocks: readonly Block[];
  /** The index in there. */
  at: number;
  table?: TableBlock;
}

function innerOf(doc: EditorState["doc"], blockId: string): Inner | null {
  const loc = locateParagraph(doc, blockId);
  if (loc?.kind === "footnote" || loc?.kind === "endnote") return { blocks: (loc.kind === "footnote" ? doc.footnotes : doc.endnotes)![loc.noteId]!, at: loc.pi };
  if (loc?.kind !== "cell" && loc?.kind !== "shape") return null;
  const host = containerBlocks(doc, loc.where)[loc.bi]!;
  if (loc.kind === "shape") return { blocks: (host as ShapeBlock).text!.blocks, at: loc.pi };
  const table = host as TableBlock;
  return { blocks: table.rows[loc.ri]!.cells[loc.ci]!.blocks, at: loc.pi, table };
}

/** Ops that delete from a place in the paragraph at `fi` up to one in that at `ti`, and join
 *  the two. A picture in between goes to `objects`, for `withoutObjects`. */
function joinInside(state: EditorState, blocks: readonly Block[], fi: number, start: number, ti: number, end: number, objects: Set<Block>, keepsLast = false): Op[] {
  const ops: Op[] = [];
  let into: string | null = null;
  for (let i = fi; i <= ti; i++) {
    const b = blocks[i]!;
    if (b.kind !== "paragraph") {
      if (state.review) into = null;
      objects.add(b);
      continue;
    }
    if (i > fi && i < ti && isHiddenParagraph(b)) {
      into = null;
      continue;
    }
    const [from, to] = [i === fi ? start : 0, i === ti ? end : textOfRuns(b.runs).length];
    if (from < to) ops.push({ type: "deleteRange", blockId: b.id, start: from, end: to });
    if (into === null) into = b.id;
    else ops.push({ type: "mergeParagraphs", firstBlockId: into });
    if (keepsLast && i === ti && into === blocks[fi]!.id && start === 0) ops.push(...lookOfRest(state, blocks[fi]!, b, end));
  }
  return ops;
}

/** What of a paragraph's style is about its place and not its look. */
const OF_ITS_PLACE = ["sectionBreak", "pageBreakBefore", "pageBreakOnly", "columnBreakBefore", "markShown"] as const satisfies readonly (keyof ParaStyle)[];

/** The op to follow a join whose first paragraph has no text: as in Word that one is gone, and what is left looks as the
 *  second, with its number. It begins a page or a column if one of them did. */
function lookOf(first: Paragraph, second: Paragraph): Op[] {
  const patch: Partial<Record<keyof ParaStyle, unknown>> = {};
  for (const key of new Set([...Object.keys(first.style), ...Object.keys(second.style)] as (keyof ParaStyle)[])) {
    if (!(OF_ITS_PLACE as readonly string[]).includes(key) && first.style[key] !== second.style[key]) patch[key] = second.style[key];
  }
  for (const key of ["pageBreakBefore", "columnBreakBefore"] as const) if (second.style[key] && !first.style[key]) patch[key] = true;
  if (patch.pageBreakBefore && second.style.pageBreakOnly) patch.pageBreakOnly = second.style.pageBreakOnly;
  return Object.keys(patch).length > 0 ? [{ type: "setParaStyle", blockId: first.id, patch: patch as Partial<ParaStyle> }] : [];
}

/** The same where everything from the start of `first` to `end` in `last` is deleted. While suggesting, its text stays. */
const lookOfRest = (state: EditorState, first: Block, last: Block, end: number): Op[] =>
  !state.review && first.kind === "paragraph" && last.kind === "paragraph" && end < textOfRuns(last.runs).length ? lookOf(first, last) : [];

/** Joins the paragraph after `first` to it. */
const joinOps = (first: Block | undefined, second: Block | undefined): Op[] =>
  first?.kind !== "paragraph" ? [] : [{ type: "mergeParagraphs", firstBlockId: first.id }, ...(second?.kind === "paragraph" && textOfRuns(first.runs) === "" && !isHiddenParagraph(first) ? lookOf(first, second) : [])];

/** Where the first and the last paragraph are. */
const endsOf = (blocks: readonly Block[]): [number, number] => {
  const at = blocks.flatMap((b, i) => (b.kind === "paragraph" ? [i] : []));
  return [at[0] ?? -1, at.at(-1) ?? -1];
};

/** Ops that empty a cell, but for its first paragraph. */
function emptyCell(state: EditorState, { blocks }: TableCell, objects: Set<Block>): Op[] {
  const [first, last] = endsOf(blocks);
  if (first < 0) return [];
  for (const b of blocks) if (b.kind !== "paragraph") objects.add(b);
  return joinInside(state, blocks, first, 0, last, textOfRuns((blocks[last] as Paragraph).runs).length, objects);
}

/** `ops`, and before them those that take the objects out of the cells of a table. That can't be
 *  suggested, so while suggesting they stay. */
function withoutObjects(state: EditorState, table: TableBlock | undefined, objects: ReadonlySet<Block>, ops: Op[]): Op[] {
  if (!table || state.review || objects.size === 0) return ops;
  const rows = table.rows.flatMap((row, rowIndex): Op[] => {
    if (!row.cells.some((c) => c.blocks.some((b) => objects.has(b)))) return [];
    return [{ type: "setTableRow", tableId: table.id, rowIndex, row: { ...row, cells: row.cells.map((c) => {
      const blocks = c.blocks.filter((b) => !objects.has(b));
      return { ...c, blocks: blocks.length > 0 || c.blocks.length === 0 ? blocks : [emptyCellPara(undefined)] };
    }) } }];
  });
  return [...rows, ...ops];
}

/** From one cell to another, or from the text into a table: what is selected goes, and the cells
 *  stay, so there is nothing to join. `all`: so do pictures beside the first and last letter. */
function clearAcross(state: EditorState, from: DocPosition, to: DocPosition, all: boolean): Op[] | null {
  const [a, z] = [locateParagraph(state.doc, from.blockId), locateParagraph(state.doc, to.blockId)];
  const storyOf = (loc: typeof a): "body" | (typeof BAND_CONTAINERS)[number] | null => (loc?.kind === "top" ? "body" : loc?.kind === "band" ? loc.band : loc?.kind === "cell" ? loc.where : null);
  const where = storyOf(a);
  if (!a || !z || where === null || where !== storyOf(z) || !("bi" in a) || !("bi" in z)) return null;
  const blocks = containerBlocks(state.doc, where);
  const ops: Op[] = [];
  for (let bi = a.bi; bi <= z.bi; bi++) {
    const b = blocks[bi]!;
    const [first, last] = [bi === a.bi, bi === z.bi];
    if (b.kind === "paragraph") {
      const [start, end] = [first ? from.offset : 0, last ? to.offset : textOfRuns(b.runs).length];
      if (!first && !last && !isHiddenParagraph(b) && !b.style.sectionBreak) ops.push({ type: "removeBlock", blockId: b.id });
      else if (start < end && !(isHiddenParagraph(b) && !first && !last)) ops.push({ type: "deleteRange", blockId: b.id, start, end });
      continue;
    }
    if (b.kind !== "table" || (!first && !last)) {
      ops.push({ type: "removeBlock", blockId: b.id });
      continue;
    }
    const inside: Op[] = [];
    const objects = new Set<Block>();
    b.rows.forEach((row, ri) => row.cells.forEach((cell, ci) => {
      if (all) for (const x of cell.blocks) if (x.kind !== "paragraph") objects.add(x);
      const past = (loc: typeof a): number => (loc.kind === "cell" ? ri - loc.ri || ci - loc.ci : 0);
      if ((first && past(a) < 0) || (last && past(z) > 0)) return;
      const [head, tail] = endsOf(cell.blocks);
      if (first && last && a.kind === "cell" && z.kind === "cell" && past(a) === 0 && past(z) === 0) inside.push(...joinInside(state, cell.blocks, a.pi, from.offset, z.pi, to.offset, objects));
      else if (first && a.kind === "cell" && past(a) === 0) inside.push(...joinInside(state, cell.blocks, a.pi, from.offset, tail, textOfRuns((cell.blocks[tail] as Paragraph).runs).length, objects));
      else if (last && z.kind === "cell" && past(z) === 0) inside.push(...joinInside(state, cell.blocks, head, 0, z.pi, to.offset, objects));
      else inside.push(...emptyCell(state, cell, objects));
    }));
    ops.push(...withoutObjects(state, b, objects, inside));
  }
  return ops;
}

/** Ops that empty the selected cells, or as typing does, only the first of them, and where the
 *  caret is then. */
function cellsEmptied(state: EditorState, onlyFirst: boolean): { ops: Op[]; at: DocPosition } | null {
  const range = cellRangeFromState(state);
  if (!range) return null;
  const grid = buildTableGrid(range.table);
  const cells = cellsInRect(grid, normalizeRect(grid, range.rect));
  const first = cells[0]?.cell.blocks.find((b) => b.kind === "paragraph");
  if (!first) return null;
  const own = new Set((onlyFirst ? cells.slice(0, 1) : cells).map((s) => s.cell));
  const objects = new Set<Block>();
  const ops = [...own].flatMap((c) => emptyCell(state, c, objects));
  return { ops: withoutObjects(state, range.table, objects, ops), at: { blockId: first.id, offset: 0 } };
}

/** What Backspace, Delete and cutting do with a selection. */
function deleteSelected(state: EditorState): Transaction | null {
  const base = state.cellSelection ? cellsEmptied(state, false) : withSelectionDeleted(state, true);
  return base && tr(base.ops, caret(base.at.blockId, base.at.offset), "typing");
}

/** Ops that remove the selected range. Cross-block: trim first tail, trim last
 *  head, drop middles (ANY top-level block kind, images and tables included),
 *  merge first+last. Caret lands at the range start.
 *  Returns null for a range that isn't in one story. `all`: it is everything in it. `keepsLast`: nothing is written in its
 *  place, so if the first paragraph goes as a whole, what is left of the last one keeps its look. */
function deleteRangeOps(state: EditorState, from: DocPosition, to: DocPosition, all = false, keepsLast = false): Op[] | null {
  // Part of such a field can't go: the whole field does.
  if (from.blockId !== to.blockId || from.offset !== to.offset) {
    from = { ...from, offset: wholeFieldAround(state.doc, from)?.start ?? from.offset };
    to = { ...to, offset: wholeFieldAround(state.doc, to)?.end ?? to.offset };
  }
  if (all && innerOf(state.doc, from.blockId)?.table) return clearAcross(state, from, to, all);
  if (from.blockId === to.blockId) {
    if (from.offset === to.offset) return [];
    return [{ type: "deleteRange", blockId: from.blockId, start: from.offset, end: to.offset }];
  }
  // Cross-paragraph: only what is in the same list of blocks is joined, not across cells.
  const [a, z] = [innerOf(state.doc, from.blockId), innerOf(state.doc, to.blockId)];
  if (a && z && a.blocks === z.blocks) {
    const objects = new Set<Block>();
    const ops = joinInside(state, a.blocks, a.at, from.offset, z.at, to.offset, objects, keepsLast);
    return withoutObjects(state, a.table, objects, ops);
  }
  if (a || z) return clearAcross(state, from, to, all);
  const fromC = containerOf(state.doc, from.blockId);
  const toC = containerOf(state.doc, to.blockId);
  if (!fromC || !toC || fromC.where !== toC.where) return null;
  const docBlocks = containerBlocks(state.doc, fromC.where);
  const fi = fromC.index;
  const ti = toC.index;
  const ops: Op[] = [];
  const firstLen = textOfBlock(state.doc, from.blockId).length;
  if (from.offset < firstLen) {
    ops.push({ type: "deleteRange", blockId: from.blockId, start: from.offset, end: firstLen });
  }
  if (to.offset > 0) {
    ops.push({ type: "deleteRange", blockId: to.blockId, start: 0, end: to.offset });
  }
  // Hidden (w:vanish) anchor paragraphs in the deleted span are PRESERVED — they
  // survive even Select-All → Delete. When any sit between the ends we also skip
  // the final merge so the two cleared paragraphs stay separate around them
  // (merging would absorb the hidden runs / orphan their block id).
  let hiddenBetween = false;
  for (let i = fi + 1; i < ti; i++) {
    const b = docBlocks[i]!;
    if (b.kind === "paragraph" && isHiddenParagraph(b)) {
      hiddenBetween = true;
      continue;
    }
    ops.push({ type: "removeBlock", blockId: b.id });
  }
  if (!hiddenBetween) {
    ops.push({ type: "mergeParagraphs", firstBlockId: from.blockId });
    if (keepsLast && from.offset === 0) ops.push(...lookOfRest(state, docBlocks[fi]!, docBlocks[ti]!, to.offset));
    if (fromC.where === "body") ops.push(...joinedBreakOps(state.doc, fi, ti));
  }
  return ops;
}

/** The selection before something is written with an input method, which is as typing over it. */
export const deleteToType = (): Command => (state) => {
  const base = withSelectionDeleted(state);
  return base && tr(base.ops, caret(base.at.blockId, base.at.offset), "typing");
};

/** Where the text ends, for a place in a note: notes go with what refers to them. */
function endOfText(doc: EditorState["doc"], { blockId }: DocPosition): DocPosition | null {
  const kind = locateParagraph(doc, blockId)?.kind;
  if (kind !== "footnote" && kind !== "endnote") return null;
  const last = bodyParagraphs(doc).filter((p) => !isHiddenParagraph(p) && locateParagraph(doc, p.id)?.kind !== "shape").at(-1);
  return last ? { blockId: last.id, offset: textOfRuns(last.runs).length } : null;
}

/** Everything that was selected, before others edit: what they make isn't in it. It ends with the text, not in a
 *  note, where only "everything" can end. */
export function allSoFar(doc: EditorState["doc"], sel: DocSelection): DocSelection {
  if (!sel.all) return sel;
  const { all: _, ...rest } = sel;
  return { ...rest, anchor: endOfText(doc, sel.anchor) ?? sel.anchor, focus: endOfText(doc, sel.focus) ?? sel.focus };
}

/** The pictures and drawings above the first text and below the last, also in tables without text. */
function besideText(doc: EditorState["doc"], from: DocPosition, to: DocPosition): Block[] {
  const [a, z] = [locateParagraph(doc, from.blockId), locateParagraph(doc, to.blockId)];
  const where = a?.kind === "top" ? "body" : a?.kind === "band" ? a.band : a?.kind === "cell" ? a.where : null;
  if (!where) return [];
  const blocks = containerBlocks(doc, where);
  const hasText = (b: Block): boolean => (b.kind === "table" ? b.rows.some((r) => r.cells.some((c) => c.blocks.some(hasText))) : b.kind === "paragraph" && !isHiddenParagraph(b));
  const first = blocks.findIndex(hasText);
  const last = blocks.map(hasText).lastIndexOf(true);
  const at = (loc: typeof a): number => (loc && "bi" in loc ? loc.bi : -1);
  return blocks.filter((b, i) => b.kind !== "paragraph" && ((i < first && at(a) === first) || (i > last && at(z) === last)));
}

export function withSelectionDeleted(
  state: EditorState,
  keepsLast = false,
): { ops: Op[]; at: DocPosition } | null {
  if (state.cellSelection) return cellsEmptied(state, true);
  const sel = state.selection;
  if (!sel) return null;
  if (isCollapsed(sel)) {
    const field = wholeFieldAround(state.doc, sel.focus);
    return { ops: [], at: field ? { ...sel.focus, offset: field.end } : sel.focus };
  }
  const [from, last] = orderedRange(state, sel);
  const to = sel.all ? (endOfText(state.doc, last) ?? last) : last;
  const ops = deleteRangeOps(state, from, to, sel.all, keepsLast);
  if (ops === null) return null;
  if (sel.all) ops.unshift(...besideText(state.doc, from, to).map((b): Op => ({ type: "removeBlock", blockId: b.id })));
  return { ops, at: { ...from, offset: wholeFieldAround(state.doc, from)?.start ?? from.offset } };
}

/** How many words the document should get; null for no goal. */
export const setWordGoal =
  (words: number | null): Command =>
  (s) => ((s.doc.wordGoal ?? null) === words ? null : tr([{ type: "setWordGoal", words }], s.selection, "command"));

export const tr = (ops: Op[], selectionAfter: DocSelection | null, origin: TransactionOrigin): Transaction => ({
  ops,
  selectionAfter,
  origin,
});

// ---------------------------------------------------------------------------

export function insertText(text: string, origin: TransactionOrigin = "typing"): Command {
  return (state) => {
    const base = withSelectionDeleted(state);
    if (!base || text.length === 0) return null;
    const op: Op = { type: "insertText", at: base.at, text };
    // A pending toggle at a collapsed caret styles the next typed text.
    // What stands beside it is what is there once the selection is gone.
    const block = blockById(state.doc, base.at.blockId);
    const left = base.ops.length > 0 ? blockById(applyOps(state.doc, base.ops), base.at.blockId) : block;
    const inherited = block && left ? besideForm(state.doc, block, styleBehind(state.doc, block, left.runs, base.at.offset)) : undefined;
    // Latin, digits and signs typed behind Hebrew aren't from the right because what is before them is.
    let typed = inherited;
    if (typed?.rtl && !hasRtlChars(text)) {
      const { rtl: _, ...rest } = typed;
      typed = rest;
    }
    if (typed && (state.pendingStyle || styleAtRuns(left!.runs, base.at.offset) !== typed)) {
      op.style = { ...typed, ...state.pendingStyle };
    }
    base.ops.push(op);
    return tr(base.ops, caret(base.at.blockId, base.at.offset + text.length), origin);
  };
}

/** The style for what comes at `offset`: as typingStyleAt, but a link ends where its text does. */
function styleBehind(doc: EditorState["doc"], p: Paragraph, runs: Run[], offset: number): CharStyle | undefined {
  const style = typingStyleAt(runs, offset);
  if (style?.link === undefined || (offset > 0 && styleOfCharAt(runs, offset)?.link === style.link)) return style;
  const { link: _, charStyleId, carried, ...rest } = style;
  // One from a Word file has the look of a link of its own.
  if (style.underline) return { ...rest, underline: false, color: styleColor(doc, p) };
  const { [PLAIN_LINK]: __, ...kept } = carried ?? {};
  return { ...rest, ...(charStyleId !== undefined ? { charStyleId } : {}), ...(Object.keys(kept).length > 0 ? { carried: kept } : {}) };
}

/** What is typed right beside a box or a choice of a form isn't in it, nor is what is typed in a
 *  new paragraph after a text field. */
function besideForm(doc: EditorState["doc"], p: Paragraph, style: CharStyle | undefined): CharStyle | undefined {
  const id = style && innermostSdtId(style);
  const props = id !== undefined ? doc.sdts?.[id] : undefined;
  // Where a template's placeholder was deleted.
  if (props?.temporary && !textOfRuns(p.runs)) return outOfControl(doc, p, id!, style!);
  if (!isFormField(props) || (props!.type === "plainText" && textOfRuns(p.runs))) return style;
  return { ...style!, sdtPath: removeSdt(style!.sdtPath, id!) };
}

/** Whether a place is right before or after a box or a choice of a form, and not in it. */
export function besideFormChoice(doc: EditorState["doc"], pos: DocPosition): boolean {
  const id = inlineSdtAtPosition(doc, pos);
  const props = id ? doc.sdts?.[id] : undefined;
  if (!isFormField(props) || props!.type === "plainText") return false;
  return findSdtRanges(doc, id!).some((r) => r.blockId === pos.blockId && (r.start === pos.offset || r.end === pos.offset));
}

/** The text field of a form that is selected whole: what is typed then goes into it. */
export function selectedFormField(state: Pick<EditorState, "doc" | "selection">): string | null {
  const { doc, selection } = state;
  if (!selection || selection.anchor.blockId !== selection.focus.blockId) return null;
  const [start, end] = [Math.min(selection.anchor.offset, selection.focus.offset), Math.max(selection.anchor.offset, selection.focus.offset)];
  const style = styleOfCharAt(blockById(doc, selection.focus.blockId)?.runs ?? [], start);
  const id = style && innermostSdtId(style);
  const props = id !== undefined ? doc.sdts?.[id] : undefined;
  if (!isFormField(props) || props!.type !== "plainText" || props!.lockContent) return null;
  const ranges = findSdtRanges(doc, id!);
  return ranges.length === 1 && ranges[0]!.start === start && ranges[0]!.end === end ? id! : null;
}

/** Enter in a form. A text field can have several paragraphs, as in Word. After one that nobody
 *  has filled in, and beside a box or a choice, the next paragraph begins. Null: not here. */
export function splitAtFormField(doc: EditorState["doc"], pos: DocPosition): Command | null {
  const id = inlineSdtAtPosition(doc, pos);
  const props = id ? doc.sdts?.[id] : undefined;
  if (!isFormField(props) || props!.lockContent) return null;
  if (props!.type !== "plainText") return besideFormChoice(doc, pos) ? splitParagraph() : null;
  const blank = props!.placeholder ? findSdtRanges(doc, id!).find((r) => r.blockId === pos.blockId) : undefined;
  return blank ? (state) => splitParagraph()({ ...state, selection: caret(blank.blockId, blank.end) }) : splitParagraph();
}

/** As `command`, but a text field of a form that would lose all its text is empty then, as in
 *  Word, and isn't gone; and a filled control that had a placeholder shows it again. A
 *  placeholder that is showing is deleted like any text, and its control with it. While
 *  suggesting, what was typed over a placeholder is only deleted. */
export function keepingFormField(command: Command, suggesting = false): Command {
  return (state) => {
    const done = command(state);
    const [op] = done?.ops.length === 1 ? done.ops : [];
    if (op?.type !== "deleteRange") return done;
    const style = styleOfCharAt(blockById(state.doc, op.blockId)?.runs ?? [], op.start);
    const id = style && innermostSdtId(style);
    const props = id === undefined ? undefined : state.doc.sdts?.[id];
    if (!props || (props.type !== "plainText" && props.type !== "richText") || props.lockContent) return done;
    const form = isFormField(props);
    // Putting a prompt back while suggesting would not be a suggestion that can be rejected.
    if (form ? props.type !== "plainText" : suggesting || props.placeholder || props.prompt === undefined) return done;
    const [all, more] = findSdtRanges(state.doc, id!);
    if (more || all?.start !== op.start || all.end !== op.end) return done;
    return setSdtContent(id!, form ? FORM_BLANK : props.prompt!, { placeholder: true })(state);
  };
}

/** Is a placeholder selected whose control goes away once something takes its place? Then what
 *  comes isn't in a control, and can have paragraphs, pictures and lists. */
export function selectedTemporary({ doc, selection: sel }: Pick<EditorState, "doc" | "selection">): { id: string; block: Paragraph; start: number; end: number } | null {
  if (!sel || isCollapsed(sel) || sel.anchor.blockId !== sel.focus.blockId) return null;
  const [start, end] = [Math.min(sel.anchor.offset, sel.focus.offset), Math.max(sel.anchor.offset, sel.focus.offset)];
  const block = blockById(doc, sel.focus.blockId);
  const style = block && styleOfCharAt(block.runs, start);
  const id = style && innermostSdtId(style);
  const props = id === undefined ? undefined : doc.sdts?.[id];
  if (!props?.temporary || !props.placeholder || props.lockContent) return null;
  const [range, more] = findSdtRanges(doc, id!);
  return !more && range?.start === start && range.end === end ? { id: id!, block: block!, start, end } : null;
}

/** What a placeholder's text looks like as ordinary text of its paragraph. */
function outOfControl(doc: EditorState["doc"], p: Paragraph, id: string, { charStyleId, sdtPath, ...style }: CharStyle): CharStyle {
  const outer = removeSdt(sdtPath, id);
  return {
    ...style,
    ...(charStyleId !== undefined && charStyleId !== "PlaceholderText" ? { charStyleId } : {}),
    ...(outer ? { sdtPath: outer } : {}),
    color: styleColor(doc, p),
  };
}

/** The document as if the selected placeholder were ordinary text. */
function withoutControl(state: EditorState, { id, block, start, end }: NonNullable<ReturnType<typeof selectedTemporary>>): EditorState {
  const runs = mapRunStylesInRange(block.runs, start, end, (s) => outOfControl(state.doc, block, id, s));
  return { ...state, doc: applyOp(state.doc, { type: "setRuns", blockId: block.id, runs }).doc };
}

/** As `command`, but what it puts in place of a selected placeholder (a paste, a field) is the
 *  control's content, and looks like the text of its paragraph. */
export function overPlaceholder(command: Command): Command {
  return (state) => {
    const temporary = selectedTemporary(state);
    const plain = temporary && withoutControl(state, temporary);
    const instead = plain && command(plain);
    if (instead?.ops.some((op) => op.type === "deleteRange" && op.blockId === temporary!.block.id && op.start === temporary!.start && op.end === temporary!.end)) {
      // Without a style of its own it would get that of what is really there.
      const style = styleOfCharAt(blockById(plain!.doc, temporary!.block.id)!.runs, temporary!.start)!;
      return { ...instead, ops: instead.ops.map((op) => (op.type === "insertText" && !op.style && op.at.blockId === temporary!.block.id ? { ...op, style } : op)) };
    }
    const done = command(state);
    const sel = state.selection;
    if (!done || !sel || sel.anchor.blockId !== sel.focus.blockId) return done;
    const [start, end] = [Math.min(sel.anchor.offset, sel.focus.offset), Math.max(sel.anchor.offset, sel.focus.offset)];
    const block = blockById(state.doc, sel.focus.blockId);
    const was = block && styleOfCharAt(block.runs, start);
    const id = was && innermostSdtId(was);
    const props = id === undefined ? undefined : state.doc.sdts?.[id];
    if (!props?.placeholder || isFormField(props) || done.ops.some((op) => op.type === "setSdtProps" && op.id === id)) return done;
    const [range, more] = findSdtRanges(state.doc, id!);
    if (more || range?.start !== start || range.end !== end) return done;
    // Only what takes the placeholder's place fills it.
    if (!done.ops.some((op) => op.type === "deleteRange" && op.blockId === sel.focus.blockId && op.start === start && op.end === end)) return done;
    const had = textOfRuns(block!.runs).slice(start, end);
    const empty = holdsEmptySdt(had, was!); // it says nothing that could be shown again
    const color = styleColor(state.doc, block!);
    const filled = (style: CharStyle): CharStyle => {
      const out: CharStyle = { ...(empty ? filledSdtStyle(style) : style), color: style.color === was!.color ? color : style.color, sdtPath: was!.sdtPath };
      if (out.charStyleId === "PlaceholderText") delete out.charStyleId;
      return out;
    };
    let put = false;
    const ops = done.ops.map((op): Op => {
      if (put || (op.type !== "insertText" && op.type !== "insertRuns") || op.at.blockId !== sel.focus.blockId || op.at.offset !== start) return op;
      put = true;
      return op.type === "insertText" ? { ...op, style: filled(op.style ?? was!) } : { ...op, runs: op.runs.map((r) => ({ ...r, style: filled(r.style) })) };
    });
    if (!put) return done;
    ops.push({ type: "setSdtProps", id: id!, props: { ...props, placeholder: false, ...(empty ? {} : { prompt: had }) } });
    return { ...done, ops };
  };
}

/** Insert a (possibly multi-paragraph) fragment at the selection. Multi-block
 *  insertion avoids index-based ops entirely: split at the caret, then grow a
 *  chain of empty paragraphs by splitting the tail at offset 0 and filling each. */
export function insertFragment(fragment: DocFragment): Command {
  return (state) => {
    const base = withSelectionDeleted(state);
    if (!base || fragment.blocks.length === 0) return null;
    const ops = base.ops;
    const at = base.at;
    const first = fragment.blocks[0]!;
    if (fragment.inline) {
      const len = textOfRuns(first.runs).length;
      if (len === 0) return null;
      ops.push({ type: "insertRuns", at, runs: first.runs });
      return tr(ops, caret(at.blockId, at.offset + len), "paste");
    }
    if (isInCell(state.doc, at.blockId)) return null; // multi-paragraph paste needs splits

    let tailPtr = freshBlockId();
    const host = blockById(state.doc, at.blockId);
    const hostBreak = host?.style.sectionBreak ? { sectionBreak: undefined } : {}; // ends up on the last piece
    ops.push({ type: "splitParagraph", at, newBlockId: tailPtr, ...secondHalf(host ?? undefined) }, ...splitBreakOps(host ?? undefined, tailPtr));
    if (textOfRuns(first.runs).length > 0) {
      ops.push({ type: "insertRuns", at, runs: first.runs });
    }
    let caretAfter = caret(tailPtr, 0);
    for (let i = 1; i < fragment.blocks.length; i++) {
      const fb = fragment.blocks[i]!;
      const isLast = i === fragment.blocks.length - 1;
      if (!isLast) {
        // tailPtr is currently the paragraph holding the post-caret text; split
        // it at 0 so tailPtr becomes an EMPTY paragraph we can fill, and the
        // post-caret text moves into a fresh tail.
        const nextTail = freshBlockId();
        ops.push({ type: "splitParagraph", at: { blockId: tailPtr, offset: 0 }, newBlockId: nextTail });
        if (textOfRuns(fb.runs).length > 0) {
          ops.push({ type: "insertRuns", at: { blockId: tailPtr, offset: 0 }, runs: fb.runs });
        }
        ops.push({ type: "setParaStyle", blockId: tailPtr, patch: { ...hostBreak, ...fb.style } });
        tailPtr = nextTail;
      } else {
        const len = textOfRuns(fb.runs).length;
        if (len > 0) {
          ops.push({ type: "insertRuns", at: { blockId: tailPtr, offset: 0 }, runs: fb.runs });
        }
        caretAfter = caret(tailPtr, len);
      }
    }
    return tr(ops, caretAfter, "paste");
  };
}

/** The field of that kind that has the character before `offset`. */
function wholeFieldEnding(doc: EditorState["doc"], blockId: string, offset: number): { start: number; end: number } | undefined {
  const p = blockById(doc, blockId);
  const token = p && tokensIn(doc, p).find((t) => t.start < offset && offset <= t.end);
  if (token) return token;
  const id = styleOfCharAt(p?.runs ?? [], offset - 1)?.fieldId;
  if (id === undefined || !isOnePiece(doc.fields?.[id])) return undefined;
  return findFieldRanges(doc, id).find((r) => r.blockId === blockId && r.start < offset && offset <= r.end);
}

/** Where deleting begins in a paragraph, and the furthest it goes: text that is struck already,
 *  while suggesting, is passed over. */
function besideStruck(state: EditorState, { blockId, offset }: DocPosition, forward: boolean): { offset: number; limit: number } {
  const struck = struckIn(state.review, blockId);
  const over = struck.find((s) => (forward ? s.start <= offset && offset < s.end : s.start < offset && offset <= s.end));
  const from = over ? (forward ? over.end : over.start) : offset;
  const next = forward ? struck.find((s) => s.start > from)?.start : struck.filter((s) => s.end < from).at(-1)?.end;
  return { offset: from, limit: next ?? (forward ? Infinity : 0) };
}

/** From a place to the start of the word before it, or over the word after it and the blanks behind
 *  that, as Word does. */
function wordBeside(text: string, offset: number, forward: boolean): number {
  const from = forward ? offset : text.slice(0, offset).trimEnd().length;
  let to = from;
  for (const s of words.segment(text)) {
    const end = s.index + s.segment.length;
    if (forward ? s.index <= from && from < end : s.index < from && from <= end) to = forward ? end : s.index;
  }
  if (!forward) return to;
  if (/^\s/.test(text.slice(from))) to = from;
  return to + /^\s*/.exec(text.slice(to))![0].length;
}

export function deleteBackward(by: "letter" | "word" = "letter"): Command {
  return (state) => {
    const sel = state.selection;
    if (state.cellSelection || (sel && !isCollapsed(sel))) return deleteSelected(state);
    if (!sel) return null;
    const { blockId } = sel.focus;
    const { offset, limit } = besideStruck(state, sel.focus, false);
    if (offset > 0 && by === "word") {
      const start = Math.max(limit, wordBeside(textOfBlock(state.doc, blockId), offset, false));
      const ops = deleteRangeOps(state, { blockId, offset: start }, { blockId, offset })!;
      return tr(ops, caret(blockId, wholeFieldAround(state.doc, { blockId, offset: start })?.start ?? start), "typing");
    }
    if (offset > 0) {
      let start = prevGrapheme(textOfBlock(state.doc, blockId), offset);
      const field = wholeFieldEnding(state.doc, blockId, offset);
      if (field) start = field.start;
      return tr(
        [{ type: "deleteRange", blockId, start, end: field?.end ?? offset }],
        caret(blockId, start),
        "typing",
      );
    }
    // At paragraph start: merge with the previous block in the SAME container
    // (body or band story; cells merge only WITHIN their own cell).
    const found = containerOf(state.doc, blockId);
    if (!found) {
      const loc = locateParagraph(state.doc, blockId);
      if (loc?.kind === "cell" && loc.pi > 0) {
        const table = containerBlocks(state.doc, loc.where)[loc.bi] as TableBlock;
        const row = table.rows[loc.ri]!;
        const cell = row.cells[loc.ci]!;
        const prevBlock = cell.blocks[loc.pi - 1]!;
        if (prevBlock.kind === "image") {
          // Backspace before an image inside a cell deletes the image.
          const cells = row.cells.slice();
          cells[loc.ci] = { ...cell, blocks: cell.blocks.filter((b) => b.id !== prevBlock.id) };
          return tr(
            [{ type: "setTableRow", tableId: table.id, rowIndex: loc.ri, row: { ...row, cells } }],
            caret(blockId, 0),
            "command",
          );
        }
        if (prevBlock.kind !== "paragraph") return null;
        return tr(
          joinOps(prevBlock, cell.blocks[loc.pi]),
          caret(prevBlock.id, textOfRuns(prevBlock.runs).length),
          "command",
        );
      }
      // Inside a shape's text box body: merge with the previous paragraph in the
      // SAME box; the box boundary stops backspace at its first paragraph (#219).
      if (loc?.kind === "shape" && loc.pi > 0) {
        const shape = containerBlocks(state.doc, loc.where)[loc.bi] as ShapeBlock;
        const prevBlock = shape.text!.blocks[loc.pi - 1]!;
        return tr(
          joinOps(prevBlock, shape.text!.blocks[loc.pi]),
          caret(prevBlock.id, textOfRuns(prevBlock.runs).length),
          "command",
        );
      }
      return null; // first paragraph of a cell/text box: the boundary stops backspace
    }
    // Word's ladder: list level/membership goes first...
    const ladder = listBackspaceLadder(state);
    if (ladder) return ladder;
    // ...then Backspace at the start of a page/column-break paragraph removes
    // the BREAK; the paragraphs merge only on the next press.
    const here = containerBlocks(state.doc, found.where)[found.index];
    if (here?.kind === "paragraph" && here.style.pageBreakBefore === true) {
      return tr(
        [{ type: "setParaStyle", blockId, patch: { pageBreakBefore: false } }],
        caret(blockId, 0),
        "command",
      );
    }
    if (here?.kind === "paragraph" && here.style.columnBreakBefore === true) {
      return tr(
        [{ type: "setParaStyle", blockId, patch: { columnBreakBefore: false } }],
        caret(blockId, 0),
        "command",
      );
    }
    const prev = containerBlocks(state.doc, found.where)[found.index - 1];
    if (!prev) return null;
    if (found.where === "body" && prev.kind === "paragraph" && prev.style.sectionBreak) {
      // The break goes first, with the empty paragraph that held it; text joins on the next press.
      const ops = removeBreakOps(state.doc, found.index - 1);
      if (holdsOnlyBreak(prev)) ops.splice(0, 1, { type: "removeBlock", blockId: prev.id });
      return tr(ops, caret(blockId, 0), "command");
    }
    if (prev.kind === "image") {
      // Backspace before an image deletes the image.
      return tr([{ type: "removeBlock", blockId: prev.id }], caret(blockId, 0), "command");
    }
    if (prev.kind !== "paragraph") return null; // table boundary: stop
    const prevLen = textOfRuns(prev.runs).length;
    return tr(
      [...joinOps(prev, here), ...(found.where === "body" ? joinedBreakOps(state.doc, found.index - 1, found.index) : [])],
      caret(prev.id, prevLen),
      "command", // structural deletes don't coalesce with typing
    );
  };
}

export function deleteForward(by: "letter" | "word" = "letter"): Command {
  return (state) => {
    const sel = state.selection;
    if (state.cellSelection || (sel && !isCollapsed(sel))) return deleteSelected(state);
    if (!sel) return null;
    const { blockId } = sel.focus;
    const { offset, limit } = besideStruck(state, sel.focus, true);
    const text = textOfBlock(state.doc, blockId);
    if (offset < text.length) {
      const field = by === "letter" ? wholeFieldEnding(state.doc, blockId, offset + 1) : undefined;
      const [from, to] = [field?.start ?? offset, field?.end ?? (by === "word" ? Math.min(limit, wordBeside(text, offset, true)) : nextGrapheme(text, offset))];
      const ops: Op[] = by === "word" ? deleteRangeOps(state, { blockId, offset: from }, { blockId, offset: to })! : [{ type: "deleteRange", blockId, start: from, end: to }];
      const [{ start, end }] = ops as [Extract<Op, { type: "deleteRange" }>];
      return { ...tr(ops, caret(blockId, start), "typing"), selectionIfKept: caret(blockId, end) };
    }
    const found = containerOf(state.doc, blockId);
    if (!found) {
      const loc = locateParagraph(state.doc, blockId);
      if (loc?.kind === "cell") {
        const table = containerBlocks(state.doc, loc.where)[loc.bi] as TableBlock;
        const row = table.rows[loc.ri]!;
        const cell = row.cells[loc.ci]!;
        const nextBlock = cell.blocks[loc.pi + 1];
        if (nextBlock?.kind === "image") {
          const cells = row.cells.slice();
          cells[loc.ci] = { ...cell, blocks: cell.blocks.filter((b) => b.id !== nextBlock.id) };
          return tr(
            [{ type: "setTableRow", tableId: table.id, rowIndex: loc.ri, row: { ...row, cells } }],
            caret(blockId, offset),
            "command",
          );
        }
        if (nextBlock?.kind === "paragraph") {
          return tr(joinOps(cell.blocks[loc.pi], nextBlock), caret(blockId, offset), "command");
        }
      }
      // Inside a shape's text box body: merge with the next paragraph in the box.
      if (loc?.kind === "shape") {
        const shape = containerBlocks(state.doc, loc.where)[loc.bi] as ShapeBlock;
        if (shape.text!.blocks[loc.pi + 1]) {
          return tr(joinOps(shape.text!.blocks[loc.pi], shape.text!.blocks[loc.pi + 1]), caret(blockId, offset), "command");
        }
      }
      return null;
    }
    const next = containerBlocks(state.doc, found.where)[found.index + 1];
    if (!next) return null;
    const here = containerBlocks(state.doc, found.where)[found.index];
    if (found.where === "body" && here?.kind === "paragraph" && here.style.sectionBreak) {
      const ops = removeBreakOps(state.doc, found.index);
      if (holdsOnlyBreak(here) && next.kind === "paragraph") {
        ops.splice(0, 1, { type: "removeBlock", blockId });
        return tr(ops, caret(next.id, 0), "command");
      }
      return tr(ops, caret(blockId, offset), "command");
    }
    if (next.kind === "image") {
      return tr([{ type: "removeBlock", blockId: next.id }], caret(blockId, offset), "command");
    }
    if (next.kind !== "paragraph") return null;
    const breaks = found.where === "body" ? joinedBreakOps(state.doc, found.index, found.index + 1) : [];
    return tr([...joinOps(here, next), ...breaks], caret(blockId, offset), "command");
  };
}

/** Takes a paragraph out of its list. One whose style has a list, as a numbered heading's, says
 *  so, or it would be back in it when the document is saved and opened. */
function withoutList(state: EditorState, p: Paragraph): Partial<ParaStyle> {
  const style = p.style.namedStyle;
  return { list: undefined, ...(style !== undefined && resolveStyle(sheetOf(state), style).para.list ? { listCleared: true } : {}) };
}

/** Enter at the end of a heading, title or caption goes on with plain text, also where headings are numbered. */
function textAfterHeading(state: EditorState, block: Paragraph, offset: number): { para: ParaStyle; char: CharStyle } | null {
  const sheet = sheetOf(state);
  const style = block.style.namedStyle ? styleById(sheet, block.style.namedStyle) : undefined;
  const length = textOfRuns(block.runs).length;
  if (!style || length === 0 || offset < length || !/^(heading ?\d|title|subtitle|caption)$/i.test(style.name)) return null;
  const { char, para } = resolveStyle(sheet, sheet.defaultStyleId);
  return { para: { ...DEFAULT_PARA_STYLE, ...para, namedStyle: sheet.defaultStyleId }, char: { ...DEFAULT_CHAR_STYLE, ...char } };
}

export function splitParagraph(): Command {
  return (state) => {
    const base = withSelectionDeleted(state);
    if (!base) return null;
    // Enter on an EMPTY list paragraph exits the list instead of splitting (Word).
    if (base.ops.length === 0) {
      const block = blockById(state.doc, base.at.blockId);
      if (block?.style.list && textOfRuns(block.runs).length === 0) {
        return tr(
          [{ type: "setParaStyle", blockId: block.id, patch: withoutList(state, block) }],
          state.selection,
          "command",
        );
      }
    }
    // Works everywhere: body, band stories, AND table cells (the op splices
    // within the cell's paragraph list) — multi-paragraph cells, like Word.
    // List membership is inherited by the split (style is cloned). A block-level
    // content control wrapping this paragraph is inherited too, so Enter inside a
    // block-level SDT keeps the new paragraph in the control (carry its sdtPath).
    const splitBlock = blockById(state.doc, base.at.blockId);
    const newBlockId = freshBlockId();
    const text = base.ops.length === 0 && splitBlock ? textAfterHeading(state, splitBlock, base.at.offset) : null;
    base.ops.push({
      type: "splitParagraph",
      at: base.at,
      newBlockId,
      ...secondHalf(splitBlock ?? undefined),
      ...(text && !splitBlock!.style.sectionBreak ? { newStyle: text.para } : {}),
      ...(splitBlock?.sdtPath?.length ? { newSdtPath: splitBlock.sdtPath } : {}),
    }, ...splitBreakOps(splitBlock ?? undefined, newBlockId));
    if (text && splitBlock!.style.sectionBreak) {
      const { sectionBreak: _, ...heading } = splitBlock!.style;
      base.ops.push({ type: "setParaStyle", blockId: newBlockId, patch: { ...Object.fromEntries(Object.keys(heading).map((k) => [k, undefined])), ...text.para } });
    }
    if (text) base.ops.push({ type: "setRuns", blockId: newBlockId, runs: [{ text: "", style: text.char }] });
    return tr(base.ops, caret(newBlockId, 0), "command");
  };
}

// ---------------------------------------------------------------------------
// Lists

import {
  defaultListDefinition,
  multilevelListDefinition,
  DEFAULT_BULLET_LIST_ID,
  DEFAULT_NUMBER_LIST_ID,
  DEFAULT_MULTILEVEL_LIST_ID,
  type ListDefinition,
} from "@cw/shared";

/** Paragraphs covered by the selection that can take a list: top-level body
 *  paragraphs and body table-cell paragraphs (Word numbers a list straight
 *  through cells in reading order). Bands and footnotes are excluded. */
function selectedTopLevelParagraphs(state: EditorState): Paragraph[] {
  const out: Paragraph[] = [];
  const seen = new Set<string>();
  for (const s of selectedSegments(state)) {
    if (seen.has(s.block.id)) continue;
    seen.add(s.block.id);
    const loc = locateParagraph(state.doc, s.block.id);
    if (loc?.kind === "top" || (loc?.kind === "cell" && loc.where === "body")) out.push(s.block);
  }
  return out;
}

/** Toggle the covered paragraphs into (or out of) the list `listId`, materializing
 *  its definition on first use. Shared by the bullet / numbered / multilevel buttons. */
function toggleListById(listId: string, makeDef: () => ListDefinition, isIn = (p: Paragraph, _doc: EditorState["doc"]): boolean => p.style.list?.listId === listId): Command {
  return (state) => {
    const sel = state.selection;
    if (!sel) return null;
    const paragraphs = selectedTopLevelParagraphs(state);
    if (paragraphs.length === 0) return null;
    const allIn = paragraphs.every((p) => isIn(p, state.doc));
    const ops: Op[] = [];
    if (!allIn && !state.doc.lists?.[listId]) {
      ops.push({ type: "setListDefinition", listId, def: makeDef() });
    }
    for (const p of paragraphs) {
      ops.push({
        type: "setParaStyle",
        blockId: p.id,
        patch: allIn
          ? withoutList(state, p)
          : { list: { listId, level: p.style.list?.level ?? 0 }, indentFirstLinePx: 0 },
      });
    }
    return tr(ops, sel, "command");
  };
}

export function toggleList(kind: "bullet" | "decimal"): Command {
  const listId = kind === "bullet" ? DEFAULT_BULLET_LIST_ID : DEFAULT_NUMBER_LIST_ID;
  // Any list of that kind is one to turn off, such as one that starts at another number.
  return toggleListById(listId, () => defaultListDefinition(kind), (p, doc) => {
    const { list } = p.style;
    const format = list && doc.lists?.[list.listId]?.levels[list.level]?.format;
    return format ? (format === "bullet") === (kind === "bullet") : list?.listId === listId;
  });
}

/** Apply a SPECIFIC list style (bullet glyph / number format) from the list
 *  pickers. Unlike toggleList this always sets the style (re)materializing its
 *  definition — picking a style never toggles the list off. */
export function applyListStyleCmd(def: ListDefinition): Command {
  return (state) => {
    const sel = state.selection;
    if (!sel) return null;
    const paragraphs = selectedTopLevelParagraphs(state);
    if (paragraphs.length === 0) return null;
    const ops: Op[] = [{ type: "setListDefinition", listId: def.id, def }];
    for (const p of paragraphs) {
      ops.push({
        type: "setParaStyle",
        blockId: p.id,
        patch: { list: { listId: def.id, level: p.style.list?.level ?? 0 }, indentFirstLinePx: 0 },
      });
    }
    return tr(ops, sel, "command");
  };
}

/** Create or replace a list definition (the List style constructor). No content
 *  re-patch is needed: markers are read live from Document.lists at layout time.
 *  Undoable via setListDefinition's inverse. */
export function upsertListDefinition(def: ListDefinition): Command {
  return (state) => tr([{ type: "setListDefinition", listId: def.id, def }], state.selection, "command");
}

/** Delete a list definition. Paragraphs still referencing it fall back to the
 *  layout engine's default marker rendering. */
export function deleteListDefinition(listId: string): Command {
  return (state) => tr([{ type: "setListDefinition", listId, def: null }], state.selection, "command");
}

/** Apply (or remove) a legal-style multilevel numbered list (1 / 1.1 / 1.1.1). */
export function toggleMultilevelList(): Command {
  return toggleListById(DEFAULT_MULTILEVEL_LIST_ID, multilevelListDefinition);
}

/** Tab / Shift+Tab at the start of a list paragraph: demote / promote. */
export function changeListLevel(delta: 1 | -1): Command {
  return (state) => {
    const sel = state.selection;
    if (!sel) return null;
    const ops = selectedSegments(state).flatMap((s) => (s.block.style.list ? listLevelOps(state, s.block, delta) : []));
    return ops.length ? tr(ops, sel, "command") : null;
  };
}

/** A numbered heading becomes the heading of the new level, as in Word. */
function listLevelOps(state: EditorState, p: Paragraph, delta: 1 | -1): Op[] {
  const list = p.style.list!;
  const level = Math.max(0, Math.min(8, list.level + delta));
  if (level === list.level) return [];
  const sheet = sheetOf(state);
  const listOf = (styleId: string): ParaStyle["list"] => resolveStyle(sheet, styleId).para.list;
  if (p.style.namedStyle !== undefined && listOf(p.style.namedStyle)?.listId === list.listId) {
    const next = sheet.styles.find((s) => {
      const own = styleType(s) === "paragraph" ? listOf(s.id) : undefined;
      return own?.listId === list.listId && own.level === level;
    });
    if (next) {
      const { char, para } = resolveStyle(sheet, next.id);
      return restyleOps(p, char, para, next.id, sheet);
    }
  }
  return [{ type: "setParaStyle", blockId: p.id, patch: { list: { listId: list.listId, level } } }];
}

const DEFAULT_TAB_STOP_PX = 48; // as in layout/engine.ts

/** Is all of one paragraph selected, as after a triple click? */
export function isParagraphSelected(state: EditorState): boolean {
  const [only, more] = selectedSegments(state);
  return !!only && !more && only.start === 0 && only.end > 0 && only.end === textOfRuns(only.block.runs).length;
}

/** Tab and Shift+Tab at the start of a paragraph or with all of it or several selected, as in Word: a list
 *  item changes its level, another paragraph its first line and then all of it. */
export function tabIndent(direction: 1 | -1): Command {
  return (state) => {
    const covered = selectedSegments(state);
    const several = covered.length > 1 || isParagraphSelected(state);
    // Selected up to the start of a paragraph: that one isn't meant.
    if (covered.length > 1 && covered[covered.length - 1]!.end === 0) covered.pop();
    const step = state.doc.defaultTabStopPx ?? DEFAULT_TAB_STOP_PX;
    const sheet = sheetOf(state);
    const ops = covered.flatMap(({ block }): Op[] => {
      if (block.style.list) return listLevelOps(state, block, direction);
      const { indentFirstLinePx: first = 0, indentLeftPx: left = 0, namedStyle } = block.style;
      const byStyle = (namedStyle !== undefined && resolveStyle(sheet, namedStyle).para.indentLeftPx) || 0;
      let patch: Partial<ParaStyle> | null = null;
      if (direction > 0) patch = !several && first === 0 ? { indentFirstLinePx: step } : { indentLeftPx: left + step };
      else if (left > 0 && (several || first <= 0 || left > byStyle)) patch = { indentLeftPx: Math.max(0, left - step) };
      else if (first > 0) patch = { indentFirstLinePx: Math.max(0, first - step) };
      return patch ? [{ type: "setParaStyle", blockId: block.id, patch }] : [];
    });
    return ops.length ? tr(ops, state.selection, "command") : null;
  };
}

/** Backspace at the start of a list paragraph: demote, then leave the list —
 *  Word's ladder, ahead of page-break removal and paragraph merging. */
export function listBackspaceLadder(state: EditorState): Transaction | null {
  const sel = state.selection;
  if (!sel || !isCollapsed(sel) || sel.focus.offset !== 0) return null;
  const block = blockById(state.doc, sel.focus.blockId);
  if (!block?.style.list || containerOf(state.doc, block.id)?.where !== "body") return null;
  const patch: Partial<ParaStyle> =
    block.style.list.level > 0
      ? { list: { listId: block.style.list.listId, level: block.style.list.level - 1 } }
      : withoutList(state, block);
  return tr([{ type: "setParaStyle", blockId: block.id, patch }], sel, "command");
}

// ---------------------------------------------------------------------------
// Sections

/** Break the section at the caret: the paragraph is split, and what follows starts as `type`
 *  says. Both parts keep the section's page setup, headers and footers. */
export function insertSectionBreak(type: SectionBreakType = "nextPage"): Command {
  return inTextOnly("sectionBreak", (state) => {
    const base = withSelectionDeleted(state);
    if (!base) return null;
    const c = containerOf(state.doc, base.at.blockId);
    if (!c || c.where !== "body") return null; // top-level body paragraphs only
    const block = blockById(state.doc, base.at.blockId);
    if (!block) return null;
    // At the start of a paragraph a continuous break goes to the end of the one before: an
    // empty paragraph would show as a gap in the page.
    const prev = state.doc.blocks[c.index - 1];
    if (type === "continuous" && base.ops.length === 0 && base.at.offset === 0 && prev?.kind === "paragraph" && !prev.style.sectionBreak) {
      return tr(insertBreakOps(state.doc, prev.id, c.index, type), caret(block.id, 0), "command");
    }
    const newBlockId = freshBlockId();
    base.ops.push({ type: "splitParagraph", at: base.at, newBlockId, ...secondHalf(block) });
    let doc = base.ops.reduce((d, op) => applyOp(d, op).doc, state.doc);
    const head = splitBreakOps(doc.blocks[c.index], newBlockId);
    for (const op of head) doc = applyOp(doc, op).doc;
    base.ops.push(...head, ...insertBreakOps(doc, block.id, c.index + 1, type));
    return tr(base.ops, caret(newBlockId, 0), "command");
  });
}

/** A command for what is only in the text itself: in a header or footer somebody is told so. */
const inTextOnly = (what: OnlyInText, cmd: Command): Command => Object.assign(cmd, { textOnly: what });

/** What a change of the page setup applies to: the caret's section, everything from its
 *  paragraph on, the paragraphs that are selected, or the whole document. */
export type SectionScope = "section" | "fromHere" | "selection" | "document";

/** Top-level blocks a scope covers, or null when the caret isn't in the body. */
function scopeRange(state: EditorState, scope: SectionScope): [number, number] | null {
  if (scope === "document") return [0, state.doc.blocks.length - 1];
  const sel = state.selection;
  if (!sel) return null;
  const [from, to] = orderedRange(state, sel);
  const topIndex = (id: string): number => {
    const loc = locateParagraph(state.doc, id);
    if (loc?.kind === "top" || (loc?.kind === "cell" && loc.where === "body") || (loc?.kind === "shape" && loc.where === "body")) return loc.bi;
    return -1;
  };
  const a = topIndex(scope === "fromHere" ? sel.focus.blockId : from.blockId);
  let b = scope === "fromHere" ? state.doc.blocks.length - 1 : topIndex(to.blockId);
  if (a < 0 || b < 0) return null;
  if (scope === "selection" && b > a && to.offset === 0) b--; // the next paragraph is only touched
  return [a, b];
}

export type { ColumnPreset } from "./sectionOps";

/** Change the page setup of a scope; `change` gets the setup of each section it covers. */
function changeGeometry(scope: SectionScope, change: (g: SectionGeometry) => Partial<SectionGeometry>): Command {
  return (state) => {
    const sel = state.selection;
    if (scope === "section") {
      const at = sectionIndexAt(state);
      return tr(setGeometryOps(state.doc, at, { ...sectionGeometryAt(state.doc, at), ...change(sectionGeometryAt(state.doc, at)) }), sel, "command");
    }
    const range = scopeRange(state, scope);
    if (!range) return null;
    const here = state.doc.blocks[range[0]]!;
    if (scope === "fromHere" && here.kind === "paragraph" && sel && sel.focus.blockId === here.id && sel.focus.offset > 0 && sel.focus.offset === textOfRuns(here.runs).length) {
      // The caret is at the end of a paragraph: "here" is what comes next.
      if (range[0] < range[1]) range[0]++;
      else {
        const newBlockId = freshBlockId();
        const split: Op = { type: "splitParagraph", at: sel.focus, newBlockId, ...secondHalf(here) };
        const doc = applyOp(state.doc, split).doc;
        return tr([split, ...setRangeGeometryOps(doc, range[0] + 1, range[1] + 1, change)], caret(newBlockId, 0), "command");
      }
    }
    return tr(setRangeGeometryOps(state.doc, range[0], range[1], change), sel, "command");
  };
}

/** Apply page-setup geometry to the caret's section (band and note stories live on the last
 *  one), or what differs from it now to another scope. */
export function applyPageSetup(geometry: SectionGeometry, scope: SectionScope = "section"): Command {
  return (state) => {
    const now = pageSetupAt(state);
    const changed = Object.fromEntries(Object.entries(geometry).filter(([k, v]) => JSON.stringify(v) !== JSON.stringify(now[k as keyof SectionGeometry])));
    return changeGeometry(scope, () => (scope === "section" ? geometry : changed))(state);
  };
}

/** Lay a scope out in columns; by default the selected text, or the section without one. */
export function setColumnsCmd(preset: ColumnPreset, scope?: SectionScope): Command {
  return (state) => {
    const to = scope ?? (state.selection && !isCollapsed(state.selection) ? "selection" : "section");
    return changeGeometry(to, (g) => ({ columns: columnsOf(preset, g) }))(state);
  };
}

/** Put text or a picture behind the text of every page; null takes it away. */
export function setWatermarkCmd(watermark: Watermark | null): Command {
  return (state) => {
    if (JSON.stringify(state.doc.watermark ?? null) === JSON.stringify(watermark)) return null;
    return tr([{ type: "setWatermark", watermark }], state.selection, "command");
  };
}

/** Index of the block the caret is in, or past the last one outside the body. */
function sectionIndexAt(state: EditorState): number {
  const sel = state.selection;
  if (!sel) return 0;
  const loc = locateParagraph(state.doc, sel.focus.blockId);
  const outsideBody =
    loc?.kind === "band" || loc?.kind === "footnote" || loc?.kind === "endnote" || (loc?.kind === "cell" && loc.where !== "body");
  return outsideBody ? state.doc.blocks.length : loc ? loc.bi : 0;
}

/** Current page-setup of the caret's section (dialog defaults). */
export function pageSetupAt(state: EditorState): SectionGeometry {
  return sectionGeometryAt(state.doc, sectionIndexAt(state));
}

/** Word's "Different first page" / "Different odd & even pages" checkboxes:
 *  enabling seeds EMPTY first/even bands (Word starts them blank); disabling
 *  removes them so pages fall back to the default header/footer. Acts on
 *  `doc.section` (the band store story editing targets). */
export function setBandVariantEnabled(kind: "first" | "even", enabled: boolean): Command {
  return (state) => {
    const bands: ["headerFirst", "footerFirst"] | ["headerEven", "footerEven"] =
      kind === "first" ? ["headerFirst", "footerFirst"] : ["headerEven", "footerEven"];
    const has = bands.some((b) => state.doc.section[b] !== undefined);
    if (enabled === has) return null;
    const seedStyle = (base: "header" | "footer"): { char: CharStyle; para: ParaStyle } => {
      const src = state.doc.section[base]?.find((b): b is Paragraph => b.kind === "paragraph");
      return {
        char: src?.runs[0]?.style ?? { ...DEFAULT_CELL_CHAR, fontSizePx: 12, color: "#5f6368" },
        para: src ? { ...src.style } : { align: base === "footer" ? "center" : "left", lineHeight: 1.4, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 },
      };
    };
    const ops: Op[] = bands.map((band) => {
      if (!enabled) return { type: "setSectionBand", band, blocks: null };
      const { char, para } = seedStyle(band.startsWith("header") ? "header" : "footer");
      return {
        type: "setSectionBand",
        band,
        blocks: [{ kind: "paragraph", id: freshBlockId(), revision: 0, runs: [{ text: "", style: char }], style: para }],
      };
    });
    return tr(ops, state.selection, "command");
  };
}

// ---------------------------------------------------------------------------
// Table of contents — entries are REAL paragraphs (lay out, paint, hit-test
// for free) tagged with `tocEntry`; their page numbers are paint-only and
// resolved per relayout, so numbers never go stale. Entry TEXT goes stale when
// headings are renamed — `insertTocCmd` regenerates (Word's update-field).

function tocEntryBlocks(doc: EditorState["doc"]): Paragraph[] {
  const out: Paragraph[] = [];
  for (let i = 0; i < doc.blocks.length; i++) {
    const b = doc.blocks[i]!;
    if (b.kind === "paragraph" && b.style.tocEntry) {
      if (b.style.tocEntry.tocId === undefined) out.push(b); // else of a list of captions
      continue;
    }
    // The generated title travels with the entries (regeneration replaces it).
    if (b.kind === "paragraph" && b.style.namedStyle === "tocTitle") out.push(b);
  }
  return out;
}

/** The ops that make the entries `old` of a list into `fresh`, which begin at `index` if
 *  there are none yet. An entry that stays as it is isn't touched, and a new one has an id
 *  that is the same for everybody: of two people who update at once, both add that one. */
export function replaceEntriesOps(doc: EditorState["doc"], old: Paragraph[], fresh: Paragraph[], list: string, index: number): { ops: Op[]; firstId: string } {
  let next = old[0] ? doc.blocks.indexOf(old[0]) : index;
  // What has come apart is put together again.
  const together = old.filter((b, i) => doc.blocks[next + i] === b);
  const kept = new Map<Paragraph, Paragraph>();
  let from = 0;
  for (const p of fresh) {
    const at = together.findIndex((was, i) => i >= from && was.style.tocEntry?.targetId === p.style.tocEntry?.targetId && sameContent(was, p));
    if (at < 0) continue;
    kept.set(p, together[at]!);
    from = at + 1;
  }
  const stay = new Set(kept.values());
  const gone = new Set<Block>(old.filter((b) => !stay.has(b)));
  const taken = new Set(doc.blocks.map((b) => b.id));
  const ops: Op[] = [...gone].map((b) => ({ type: "removeBlock", blockId: b.id }));
  const ids = fresh.map((p) => {
    const was = kept.get(p);
    if (was) {
      next++;
      return was.id;
    }
    const target = p.style.tocEntry?.targetId ?? "title";
    let id = `${list}-${target}`;
    // Not that of the entry it replaces either: a suggestion to do so tells them apart by it.
    for (let n = 2; taken.has(id); n++) id = `${list}-${n}-${target}`;
    taken.add(id);
    ops.push({ type: "insertBlock", index: next++, block: { ...p, id } });
    return id;
  });
  return { ops, firstId: ids[0]! };
}

/** Insert a TOC at the caret, or REGENERATE the existing one (Word's F9). When
 *  regenerating WITHOUT an explicit look, the existing TOC's title presence and
 *  per-level styling are preserved, so an imported TOC isn't clobbered with the
 *  editor defaults. An explicit `opts` (the headless backend route) still wins. */
export function insertTocCmd(opts?: TocOptions): Command {
  return inTextOnly("contents", (state) => {
    const existing = tocEntryBlocks(state.doc);
    const effectiveOpts = opts ?? (existing.length > 0 ? tocOptionsFromExisting(state.doc) : undefined);
    const fresh = buildTocParagraphs(agreedDocument(state), effectiveOpts);
    if (!fresh.some((p) => p.style.tocEntry)) return null; // no headings -> nothing to list
    keepTocBreaks(existing, fresh);
    const sel = state.selection;
    const loc = sel ? locateParagraph(state.doc, sel.focus.blockId) : null;
    const insertIndex =
      loc && (loc.kind === "top" || (loc.kind === "cell" && loc.where === "body")) ? loc.bi : 0;
    const { ops, firstId } = replaceEntriesOps(state.doc, existing, fresh, "toc", insertIndex);
    return ops.length > 0 ? tr(ops, caret(firstId, 0), "command") : null;
  });
}

/** Derive TocOptions that REPRODUCE the document's current TOC look — its title
 *  (or none) and each level's char/para styling sampled from existing entries —
 *  so regenerating an imported TOC doesn't clobber it with the editor defaults. */
function tocOptionsFromExisting(doc: EditorState["doc"]): TocOptions {
  const blocks = tocEntryBlocks(doc);
  const opts: TocOptions = {};

  // Title: reuse the existing generated title, or suppress it entirely when the
  // TOC has none (the common imported case — Word's title is a separate heading
  // we don't touch). Without this, the default "Table of Contents" gets injected.
  const titlePara = blocks.find((b) => b.style.namedStyle === "tocTitle" && !b.style.tocEntry);
  if (titlePara) {
    opts.title = {
      text: textOfRuns(titlePara.runs),
      ...(titlePara.runs[0] ? { char: titlePara.runs[0].style } : {}),
      para: titlePara.style,
      ...(titlePara.style.namedStyle ? { namedStyle: titlePara.style.namedStyle } : {}),
    };
  } else {
    opts.title = null;
  }

  // Per-level styling: the first existing entry of each level supplies the look.
  // Strip the run's stale in-document `link` (each entry links to its OWN heading
  // via tocEntry.targetId; a copied "#anchor" would point every entry at one) — and,
  // when the sample WAS a link, its underline + link color AND its "Hyperlink"
  // character-style reference too: those come from the internal `\l` hyperlink Word
  // applies to TOC entries (imported as rStyle "Hyperlink" → both direct formatting
  // and a `charStyleId`), not an intentional look. Keeping them made a regenerated
  // TOC read as underlined blue links — and a retained `charStyleId` would re-emit
  // `w:rStyle` on export so Word reapplies the underline on reopen. Dropping all
  // three matches a freshly-generated TOC.
  const levels: Record<number, { char?: Partial<CharStyle>; para?: Partial<ParaStyle> }> = {};
  for (const b of blocks) {
    const te = b.style.tocEntry;
    if (!te || levels[te.level]) continue;
    const sampleChar = b.runs[0]?.style;
    const char: Partial<CharStyle> | undefined = sampleChar ? { ...sampleChar } : undefined;
    if (char) {
      if (char.link) {
        delete char.underline;
        delete char.color;
        delete char.charStyleId;
      }
      delete char.link;
    }
    levels[te.level] = { ...(char ? { char } : {}), para: b.style };
  }
  if (Object.keys(levels).length > 0) opts.levels = levels;
  return opts;
}

/** Refresh an existing TOC in place (Word's F9): re-list headings + recompute
 *  page numbers while PRESERVING the current TOC's title presence and styling.
 *  Distinct from insertTocCmd, which (re)builds with the caller's/default look. */
export function updateTocFieldCmd(): Command {
  return (state) => insertTocCmd(tocOptionsFromExisting(state.doc))(state);
}

/** The part of `recalculateToc` that isn't numbers: the lines go along with suggestions
 *  and with what has changed in the headings since, in place. Nothing is listed anew, which would take the look and the lines that a file has. */
export function updateTocTextCmd(): Command {
  return (state) => {
    const { doc, selection } = state;
    const entries = doc.blocks.filter(isContentsEntry);
    if (entries.length === 0) return null;
    const ops = contentsUpdate(doc, state.suggested);
    if (ops.length === 0) return null;
    const changed = new Set(ops.map((o) => ("blockId" in o ? o.blockId : undefined)));
    const inside = selection && [selection.anchor, selection.focus].some((p) => changed.has(p.blockId));
    const start = inside && entries.find((e) => !ops.some((o) => o.type === "removeBlock" && o.blockId === e.id));
    const caret = start ? { blockId: start.id, offset: 0 } : null;
    return tr(ops, !inside ? selection : caret && { anchor: caret, focus: caret }, "command");
  };
}

/** Apply edited TOC field switches (`\o` level range, `\h`, `\z`, `\u`, `\p`, …):
 *  persist them on `doc.tocInstruction` AND regenerate the entries so the change
 *  takes visible effect (a wider `\o` range lists more levels), preserving the
 *  current TOC's look. The instruction is the export source of truth, so this also
 *  round-trips to `.docx`. */
export function setTocSwitchesCmd(sw: TocSwitches): Command {
  return (state) => {
    const instruction = buildTocInstruction(sw);
    const setInstr: Op = { type: "setTocInstruction", instruction };
    // buildTocParagraphs reads tocInstruction for the level range, so regenerate
    // against a copy that already has the new instruction; the resulting block ops
    // are independent of it and ride in the same transaction after setInstr.
    const withInstr: EditorState = { ...state, doc: { ...state.doc, tocInstruction: instruction } };
    const regen = insertTocCmd(tocOptionsFromExisting(withInstr.doc))(withInstr);
    if (!regen) return tr([setInstr], state.selection, "command");
    return tr([setInstr, ...regen.ops], regen.selectionAfter, "command");
  };
}

// ---------------------------------------------------------------------------
// Generic custom fields (Document.fields). A contiguous run of body blocks
// sharing a `fieldId` is the field's result region; "Update Field" replaces it
// with freshly-resolved content. TOC keeps its own tocEntry path (insertTocCmd).

/** Classify the field (if any) the block at `blockId` belongs to — drives the
 *  "Update Field (…)" context-menu entry. */
export function fieldAtBlock(
  doc: EditorState["doc"],
  blockId: string,
): { kind: "toc"; tocId?: string } | { kind: "custom"; def: import("@cw/shared").FieldDef } | null {
  const b = blockById(doc, blockId);
  if (!b) return null;
  const tocId = b.style.tocEntry?.tocId;
  if (tocId !== undefined) return { kind: "toc", tocId };
  if (b.kind === "paragraph" && (b.style.tocEntry || b.style.namedStyle === "tocTitle")) return { kind: "toc" };
  if (b.fieldId && doc.fields?.[b.fieldId]) return { kind: "custom", def: doc.fields[b.fieldId]! };
  return null;
}

/** Replace a custom field's result with `blocks` (re-stamped with the fieldId, fresh ids so
 *  they never collide with the originals). Text before and after the field in its first and
 *  last paragraph stays. The instruction is untouched, so it round-trips. */
export function replaceFieldResultCmd(fieldId: string, blocks: Block[]): Command {
  return (state) => {
    const only = blocks[0];
    if (!only) return null;
    const all = state.doc.blocks;
    const def = state.doc.fields?.[fieldId];
    const ranges = findFieldRanges(state.doc, fieldId);
    const tag = (runs: Run[]): Run[] => runs.map((r) => ({ ...r, style: { ...r.style, fieldId } }));
    if (def?.kind === "builtin") {
      const at = ranges[0];
      if (!at) return null;
      if (blocks.length === 1 && only.kind === "paragraph") {
        const { blockId, start, end } = at;
        const ops: Op[] = [{ type: "deleteRange", blockId, start, end }, { type: "insertRuns", at: { blockId, offset: start }, runs: tag(only.runs) }];
        return tr(ops, caret(blockId, start + runsTextLen(only.runs)), "command");
      }
      if (ranges.length > 1) return null;
    }
    const holds = (b: Block | undefined): boolean => !!b && (b.fieldId === fieldId || ranges.some((r) => r.blockId === b.id));
    const lo = all.findIndex(holds);
    if (lo < 0) return null;
    let hi = lo;
    while (holds(all[hi + 1])) hi++;
    const [first, last] = [all[lo]!, all[hi]!];
    const from = ranges.find((r) => r.blockId === first.id)?.start ?? 0;
    const to = ranges.filter((r) => r.blockId === last.id).at(-1)?.end;
    const ops: Op[] = [];
    if (last.kind === "paragraph" && to !== undefined && to < runsTextLen(last.runs)) {
      const newBlockId = freshBlockId();
      ops.push({ type: "splitParagraph", at: { blockId: last.id, offset: to }, newBlockId, ...secondHalf(last) }, ...splitBreakOps(last, newBlockId));
    }
    if (from > 0) ops.push({ type: "deleteRange", blockId: first.id, start: from, end: lo === hi ? to! : runsTextLen((first as Paragraph).runs) });
    const index = from > 0 ? lo + 1 : lo;
    for (let i = hi; i >= index; i--) ops.push({ type: "removeBlock", blockId: all[i]!.id });
    if (def?.kind === "builtin") ops.push({ type: "setField", id: fieldId, def: { ...def, kind: "custom" } });
    const fresh = blocks.map((b): Block => ({ ...(b.kind === "paragraph" ? { ...b, runs: tag(b.runs) } : b), id: freshBlockId(), fieldId }));
    fresh.forEach((block, k) => ops.push({ type: "insertBlock", index: index + k, block }));
    return tr(ops, caret(fresh[0]!.id, 0), "command");
  };
}

// ---------------------------------------------------------------------------
// Content controls (OOXML w:sdt) — runs sharing a CharStyle.sdtPath form one
// inline control (nested controls share a path PREFIX); block-level controls live
// on Block.sdtPath. Properties live in Document.sdts. Placeholder text is gray and
// replaced WHOLE on first input (Word).

export interface SdtRange {
  blockId: string;
  start: number;
  end: number;
}

/** Re-style runs in [start,end) via `fn` (others pass through), splitting and
 *  renormalizing. Used to add/remove a single sdt id on a sub-range when a
 *  uniform patch won't do (each run's path is transformed independently). */
function mapRunStylesInRange(runs: Run[], start: number, end: number, fn: (s: CharStyle) => CharStyle): Run[] {
  const [head, fromStart] = splitRunsAt(runs, start);
  const [middle, tail] = splitRunsAt(fromStart, end - start);
  const styled = middle.map((r) => ({ text: r.text, style: fn(r.style) }));
  const fallback = styled[0]?.style ?? head[0]?.style ?? tail[0]?.style ?? runs[0]?.style ?? DEFAULT_CELL_CHAR;
  return normalizeRuns([...head, ...styled, ...tail], fallback);
}

/** Every contiguous span belonging to control `id`, document order. Membership is
 *  path-aware: a run whose inline `sdtPath` contains `id` (at any nesting level),
 *  or a run in a block whose block-level `sdtPath` contains `id` (whole-paragraph
 *  block control). */
export function findSdtRanges(doc: EditorState["doc"], id: string): SdtRange[] {
  const out: SdtRange[] = [];
  for (const p of paragraphsOf(doc)) {
    const blockMember = p.sdtPath?.includes(id) ?? false;
    let off = 0;
    let open: SdtRange | null = null;
    for (const r of p.runs) {
      if (blockMember || inSdt(r.style, id)) {
        if (open) open.end = off + r.text.length;
        else open = { blockId: p.id, start: off, end: off + r.text.length };
      } else if (open) {
        out.push(open);
        open = null;
      }
      off += r.text.length;
    }
    if (open) out.push(open);
  }
  return out;
}

/** The control containing a position (the run at the caret, either side). An
 *  untagged spot inside a table a block-level control wraps — an empty cell, or a
 *  blank line in a cell, neither of which carries the sdtId on a run — still
 *  belongs to that control, so fall back to the table's wrapping control. */
export function sdtAtPosition(doc: EditorState["doc"], pos: DocPosition): string | null {
  const block = blockById(doc, pos.blockId);
  if (!block) return null;
  let off = 0;
  let before: string | null = null;
  let after: string | null = null;
  for (const r of block.runs) {
    const end = off + r.text.length;
    if (pos.offset > off && pos.offset <= end) before = innermostSdtId(r.style) ?? null;
    if (pos.offset >= off && pos.offset < end) after = innermostSdtId(r.style) ?? null;
    off = end;
  }
  const direct = after ?? before;
  if (direct) return direct;
  // No inline control on the runs — a block-level control wrapping this paragraph?
  if (block.sdtPath?.length) return block.sdtPath[block.sdtPath.length - 1]!;
  const loc = locateParagraph(doc, pos.blockId);
  if (loc?.kind !== "cell") return null;
  const table = containerBlocks(doc, loc.where)[loc.bi];
  if (table?.kind !== "table") return null;
  // A block-level control wrapping the whole table, else the dominant cell control.
  if (table.sdtPath?.length) return table.sdtPath[table.sdtPath.length - 1]!;
  return dominantCellSdt(table);
}

/** The hyperlink URL on the run at `pos` (favouring the run the caret is entering,
 *  else the one it's leaving), or null. Position-based analog of the point-based
 *  `linkAt` (geometry.ts): links live on run styles (`run.style.link`), so this
 *  scans the caret paragraph's runs — used to drive the hyperlink context toolbar. */
export function linkAtPosition(doc: EditorState["doc"], pos: DocPosition): string | null {
  const block = blockById(doc, pos.blockId);
  if (!block) return null;
  let off = 0;
  let before: string | null = null;
  let after: string | null = null;
  for (const r of block.runs) {
    const end = off + r.text.length;
    if (pos.offset > off && pos.offset <= end) before = r.style.link ?? null;
    if (pos.offset >= off && pos.offset < end) after = r.style.link ?? null;
    off = end;
  }
  return after ?? before;
}

/** The footnote/endnote whose superscript marker run sits at `pos` (favouring the
 *  run the caret is entering, else the one it's leaving), or null. Note markers are
 *  single superscript runs carrying `footnoteRef`/`endnoteRef`; this scans the caret
 *  paragraph's runs the same way `linkAtPosition` scans for links, and drives the
 *  footnote/endnote context toolbar. */
export function noteAtPosition(
  doc: EditorState["doc"],
  pos: DocPosition,
): { kind: "footnote" | "endnote"; id: string } | null {
  const block = blockById(doc, pos.blockId);
  if (!block || block.kind !== "paragraph") return null;
  const noteOf = (r: Run): { kind: "footnote" | "endnote"; id: string } | null =>
    r.style.footnoteRef
      ? { kind: "footnote", id: r.style.footnoteRef }
      : r.style.endnoteRef
        ? { kind: "endnote", id: r.style.endnoteRef }
        : null;
  let off = 0;
  let before: { kind: "footnote" | "endnote"; id: string } | null = null;
  let after: { kind: "footnote" | "endnote"; id: string } | null = null;
  for (const r of block.runs) {
    const end = off + r.text.length;
    if (pos.offset > off && pos.offset <= end) before = noteOf(r);
    if (pos.offset >= off && pos.offset < end) after = noteOf(r);
    off = end;
  }
  return after ?? before;
}

/** The INLINE content control directly on the run at `pos`, ignoring any
 *  block-level control wrapping the whole paragraph/table. Splitting a paragraph
 *  is only unsafe INSIDE an inline control (it can't span a paragraph break); a
 *  block-level control can legitimately hold many paragraphs, so Enter must work
 *  there. Used by the Enter handler to decide whether to allow the split. */
export function inlineSdtAtPosition(doc: EditorState["doc"], pos: DocPosition): string | null {
  const block = blockById(doc, pos.blockId);
  if (!block) return null;
  let off = 0;
  let before: string | null = null;
  let after: string | null = null;
  for (const r of block.runs) {
    const end = off + r.text.length;
    if (pos.offset > off && pos.offset <= end) before = innermostSdtId(r.style) ?? null;
    if (pos.offset >= off && pos.offset < end) after = innermostSdtId(r.style) ?? null;
    off = end;
  }
  return after ?? before;
}

/** The full outer→inner content-control chain at a position: a containing table's
 *  block-level controls (when the position is in a cell), then the paragraph's
 *  block-level controls, then the run's inline controls. Empty when none. Drives
 *  the nested-control adornment (frames + breadcrumb). */
export function sdtStackAtPosition(doc: EditorState["doc"], pos: DocPosition): string[] {
  const block = blockById(doc, pos.blockId);
  if (!block) return [];
  let before: string[] | undefined;
  let after: string[] | undefined;
  let off = 0;
  for (const r of block.runs) {
    const end = off + r.text.length;
    if (pos.offset > off && pos.offset <= end) before = r.style.sdtPath;
    if (pos.offset >= off && pos.offset < end) after = r.style.sdtPath;
    off = end;
  }
  const inline = after ?? before ?? [];
  const blockPath = block.sdtPath ?? [];
  let tablePath: string[] = [];
  const loc = locateParagraph(doc, pos.blockId);
  if (loc?.kind === "cell") {
    const table = containerBlocks(doc, loc.where)[loc.bi];
    if (table?.kind === "table") tablePath = table.sdtPath ?? [];
  }
  return [...tablePath, ...blockPath, ...inline];
}

// Inline fields (OOXML complex field) — contiguous runs sharing a CharStyle.fieldId
// form one inline field's RESULT; the definition lives in Document.fields. Mirrors
// the SDT helpers above (block-region fields use Block.fieldId + fieldAtBlock).

/** Every contiguous run span carrying this inline fieldId, document order. */
export function findFieldRanges(doc: EditorState["doc"], id: string): SdtRange[] {
  const out: SdtRange[] = [];
  for (const p of paragraphsOf(doc)) {
    let off = 0;
    let open: SdtRange | null = null;
    for (const r of p.runs) {
      if (r.style.fieldId === id) {
        if (open) open.end = off + r.text.length;
        else open = { blockId: p.id, start: off, end: off + r.text.length };
      } else if (open) {
        out.push(open);
        open = null;
      }
      off += r.text.length;
    }
    if (open) out.push(open);
  }
  return out;
}

/** The inline field id at a position (the run on either side of the caret), or null. */
export function fieldAtPosition(doc: EditorState["doc"], pos: DocPosition): string | null {
  const block = blockById(doc, pos.blockId);
  if (!block) return null;
  let off = 0;
  let before: string | null = null;
  let after: string | null = null;
  for (const r of block.runs) {
    const end = off + r.text.length;
    if (pos.offset > off && pos.offset <= end) before = r.style.fieldId ?? null;
    if (pos.offset >= off && pos.offset < end) after = r.style.fieldId ?? null;
    off = end;
  }
  return after ?? before;
}

const runsTextLen = (runs: Run[]): number => runs.reduce((n, r) => n + r.text.length, 0);

/** Resolvers a cross-reference field needs to materialize its result. REF text is
 *  pure (read from the model); PAGEREF's page needs layout, so the editor supplies
 *  it — absent, PAGEREF shows a "?" placeholder until Update Field. */
export interface CrossRefResolvers {
  shown?: string;
  refText?: (bookmark: string) => string | undefined;
  pageRef?: (bookmark: string) => number | string | undefined;
}

/** The text a bookmark currently spans — a REF cross-reference's live result.
 *  Resolves single-block bookmarks exactly; a cross-block bookmark yields its
 *  start block's tail (best effort). Undefined → caller falls back to the name. */
function bookmarkText(doc: EditorState["doc"], name: string): string | undefined {
  const range = doc.bookmarks?.[name];
  if (!range) return undefined;
  const block = blockById(doc, range.start.blockId);
  if (!block || block.kind !== "paragraph") return undefined;
  const full = textOfRuns(block.runs);
  if (range.whole) return full || undefined;
  const end = range.end.blockId === range.start.blockId ? range.end.offset : full.length;
  const text = full.slice(range.start.offset, end);
  return text.length > 0 ? text : undefined;
}

/** Field-eval context that always resolves REF text from `doc`, plus any
 *  editor-supplied resolvers (e.g. a layout-backed PAGEREF page lookup). */
const fieldEvalCtx = (doc: EditorState["doc"], resolvers?: CrossRefResolvers) => ({
  now: new Date(),
  refText: (bm: string) => bookmarkText(doc, bm),
  ...resolvers,
});

/** Evaluate a field spec to its result runs, all tagged with the field id (a
 *  `{token}` run for PAGE/NUMPAGES, materialized text for DATE/TIME/IF/REF/PAGEREF). */
function fieldResultRuns(spec: FieldSpec, baseStyle: CharStyle, id: string, doc: EditorState["doc"], resolvers?: CrossRefResolvers): Run[] {
  const res = evaluateField(spec, baseStyle, fieldEvalCtx(doc, resolvers));
  const runs = res.kind === "token" ? [{ text: res.token, style: baseStyle }] : res.runs;
  return runs.map((r) => ({ text: r.text, style: { ...r.style, fieldId: id } }));
}

export const fieldBaseStyle = (doc: EditorState["doc"], blockId: string, offset: number): CharStyle | undefined => {
  const block = blockById(doc, blockId);
  return block && styleBehind(doc, block, block.runs, offset);
};

/** Insert a built-in field at the caret: register its FieldDef and insert the
 *  fieldId-tagged result runs. */
export function insertFieldCmd(spec: FieldSpec, resolvers?: CrossRefResolvers, locale?: string): Command {
  return (state) => {
    const base = withSelectionDeleted(state);
    if (!base) return null;
    const around = fieldBaseStyle(state.doc, base.at.blockId, base.at.offset);
    if (!around) return null;
    // A date is written in the language it was chosen in, which names its month.
    const baseStyle = locale ? { ...around, lang: { ...around.lang, val: locale } } : around;
    const id = freshBlockId();
    const def: FieldDef = { id, instruction: buildInstruction(spec), name: spec.type, kind: "builtin", spec };
    const build = (r?: CrossRefResolvers): [Run[], Op[]] => {
      const runs = fieldResultRuns(spec, baseStyle, id, state.doc, r);
      return [runs, [...base.ops, { type: "setField", id, def }, { type: "insertRuns", at: base.at, runs }]];
    };
    const [runs, ops] = withShown(state.doc, spec, id, build, resolvers);
    if (runs.length === 0) return null;
    return tr(ops, caret(base.at.blockId, base.at.offset + runsTextLen(runs)), "command");
  };
}

/** A page number in the middle of a line of its own: the caret's, if that is empty, or a new one below it. */
export function insertPageNumberLine(): Command {
  return (state) => {
    const at = state.selection?.focus;
    const p = at && blockById(state.doc, at.blockId);
    if (!p) return null;
    const length = textOfRuns(p.runs).length;
    const blockId = length === 0 ? p.id : freshBlockId();
    const ops: Op[] = [
      ...(length === 0 ? [] : [{ type: "splitParagraph" as const, at: { blockId: p.id, offset: length }, newBlockId: blockId }]),
      { type: "setParaStyle", blockId, patch: { align: "center" } },
    ];
    const field = insertFieldCmd({ type: "PAGE" })({ ...state, doc: applyOps(state.doc, ops), selection: caret(blockId, 0) });
    return field && { ...field, ops: [...ops, ...field.ops] };
  };
}

/** Build the edit that makes a field; if its text is worked out, build it again with the
 *  text that the first one gives it there. */
function withShown(
  doc: EditorState["doc"], spec: FieldSpec, id: string,
  build: (r?: CrossRefResolvers) => [Run[], Op[]], resolvers?: CrossRefResolvers,
): [Run[], Op[]] {
  const first = build(resolvers);
  if (!isDerivedField(spec)) return first;
  const shown = resolveReferences(applyOps(doc, first[1])).shown.get(id);
  return shown === undefined ? first : build({ ...resolvers, shown });
}

/** Re-define an existing inline field and replace its result in place. */
export function editFieldCmd(fieldId: string, spec: FieldSpec, resolvers?: CrossRefResolvers): Command {
  return (state) => {
    const ranges = findFieldRanges(state.doc, fieldId);
    if (ranges.length === 0) return null;
    const blockId = ranges[0]!.blockId;
    const same = ranges.filter((r) => r.blockId === blockId);
    const start = Math.min(...same.map((r) => r.start));
    const end = Math.max(...same.map((r) => r.end));
    const baseStyle = fieldBaseStyle(state.doc, blockId, start);
    if (!baseStyle) return null;
    const def: FieldDef = { id: fieldId, instruction: buildInstruction(spec), name: spec.type, kind: "builtin", spec };
    const [runs, ops] = withShown(state.doc, spec, fieldId, (r) => {
      const result = fieldResultRuns(spec, baseStyle, fieldId, state.doc, r);
      return [result, [
        { type: "setField", id: fieldId, def },
        { type: "deleteRange", blockId, start, end },
        { type: "insertRuns", at: { blockId, offset: start }, runs: result },
      ]];
    }, resolvers);
    return tr(ops, caret(blockId, start + runsTextLen(runs)), "command");
  };
}

/** Recompute an existing field's result (Word's F9): DATE/TIME refresh to now, IF
 *  re-evaluates, REF/PAGEREF re-resolve their bookmark. PAGE/NUMPAGES are
 *  layout-resolved per page, so they're a no-op. */
export function updateFieldCmd(fieldId: string, resolvers?: CrossRefResolvers): Command {
  return (state) => {
    const def = state.doc.fields?.[fieldId];
    if (!def?.spec || def.spec.type === "PAGE" || def.spec.type === "NUMPAGES" || def.spec.type === "MERGEFIELD") return null;
    return editFieldCmd(fieldId, def.spec, resolvers)(state);
  };
}

/** The control wrapping a table — the block-level container: it is in several cells, and in most
 *  of those with text. One within a cell isn't that of the others, as in a template with a
 *  placeholder in each: what is typed elsewhere would go into it. */
function dominantCellSdt(table: TableBlock): string | null {
  const cellsWith = new Map<string, number>();
  let written = 0;
  for (const row of table.rows) {
    for (const cell of row.cells) {
      const ids = new Set<string>();
      for (const b of cell.blocks) {
        for (const bid of b.sdtPath ?? []) ids.add(bid);
        if (b.kind === "paragraph") for (const r of b.runs) for (const sid of r.style.sdtPath ?? []) ids.add(sid);
      }
      if (cell.blocks.some((b) => b.kind !== "paragraph" || textOfRuns(b.runs).trim())) written++;
      for (const id of ids) cellsWith.set(id, (cellsWith.get(id) ?? 0) + 1);
    }
  }
  let best: string | null = null;
  let bestN = Math.max(1, written / 2);
  for (const [id, n] of cellsWith) {
    if (n > bestN) {
      best = id;
      bestN = n;
    }
  }
  return best;
}

const PLACEHOLDER_TEXT: Record<SdtType, string> = {
  richText: "Click or tap here to enter text.",
  plainText: "Click or tap here to enter text.",
  checkbox: "☐",
  dropDown: "Choose an item.",
  comboBox: "Choose an item.",
  date: "Click or tap to enter a date.",
};

/** They are part of the document, so they are in its language. */
const PLACEHOLDER_UKRAINIAN: Record<SdtType, string> = {
  richText: "Клацніть або торкніться тут, щоб ввести текст.",
  plainText: "Клацніть або торкніться тут, щоб ввести текст.",
  checkbox: "☐",
  dropDown: "Виберіть елемент.",
  comboBox: "Виберіть елемент.",
  date: "Клацніть або торкніться, щоб ввести дату.",
};

const SDT_PLACEHOLDER_COLOR = "#767676";

let sdtCounter = 0;
const freshSdtId = (): string => `sdt_${Date.now().toString(36)}_${sdtCounter++}`;

/** Insert a content control at the caret (placeholder content) or wrap the
 *  selected text (becomes the control's content). */
export function insertContentControl(type: SdtType, props: Partial<SdtProps> = {}): Command {
  return (state) => {
    const sel = state.selection;
    if (!sel) return null;
    const id = freshSdtId();
    const full: SdtProps = { type, ...props };
    if (type === "checkbox") full.checked = props.checked ?? false;
    const ops: Op[] = [];
    if (!isCollapsed(sel) && type !== "checkbox") {
      // Wrap the selection: its text becomes real (non-placeholder) content.
      const [from, to] = orderedRange(state, sel);
      if (from.blockId !== to.blockId) return null; // inline controls only
      const block = blockById(state.doc, from.blockId);
      if (!block) return null;
      ops.push({ type: "setSdtProps", id, props: full });
      ops.push({
        type: "setRuns",
        blockId: from.blockId,
        // Append to any existing inline ancestry so wrapping inside another control nests.
        runs: mapRunStylesInRange(block.runs, from.offset, to.offset, (s) => ({ ...s, sdtPath: pushSdt(s.sdtPath, id) })),
      });
      return tr(ops, sel, "command");
    }
    // Collapsed caret: insert gray placeholder content (checkbox: the glyph).
    const at = isCollapsed(sel) ? sel.focus : orderedRange(state, sel)[0];
    const block = blockById(state.doc, at.blockId);
    if (!block) return null;
    const inherited = styleBehind(state.doc, block, block.runs, at.offset) ?? DEFAULT_CELL_CHAR;
    const isCheckbox = type === "checkbox";
    const placeholder = (isUkrainian(state.doc) ? PLACEHOLDER_UKRAINIAN : PLACEHOLDER_TEXT)[type];
    if (!isCheckbox) full.placeholder = true;
    ops.push({ type: "setSdtProps", id, props: full });
    ops.push({
      type: "insertText",
      at,
      text: placeholder,
      style: {
        ...inherited,
        color: isCheckbox ? inherited.color : SDT_PLACEHOLDER_COLOR,
        sdtPath: pushSdt(inherited.sdtPath, id),
        link: undefined,
      },
    });
    const len = placeholder.length;
    return tr(
      ops,
      {
        anchor: { blockId: at.blockId, offset: at.offset },
        focus: { blockId: at.blockId, offset: at.offset + len },
      },
      "command",
    );
  };
}

/** Wrap a SELECTED IMAGE OBJECT in a block-level content control. The text-based
 *  insertContentControl can't act on an object selection (its `state.selection` is
 *  null while an image is selected), so this is the object-side entry: tag the image
 *  block with a fresh sdtId — appended to any existing block-level ancestry, so it
 *  nests — and register the control's props. The image is the control's real content
 *  (no placeholder). Works for a top-level image and one inside a table cell. */
export function wrapImageInContentControl(blockId: string, type: SdtType = "richText", props: Partial<SdtProps> = {}): Command {
  return (state) => {
    const loc = locateImage(state.doc, blockId);
    if (!loc) return null;
    const id = freshSdtId();
    const full: SdtProps = { type, ...props };
    const updated: ImageBlock = {
      ...loc.image,
      sdtPath: pushSdt(loc.image.sdtPath, id),
      revision: loc.image.revision + 1,
    };
    const ops: Op[] = [{ type: "setSdtProps", id, props: full }];
    if (loc.kind === "top") {
      // No "set block sdtPath" op exists; remove+insert the same id is the
      // established block-rewrite pattern (cf. replaceSdtBlockSpan).
      ops.push({ type: "removeBlock", blockId });
      ops.push({ type: "insertBlock", index: loc.index, block: updated, where: loc.where });
    } else {
      const table = state.doc.blocks[loc.bi] as TableBlock;
      const row = table.rows[loc.ri]!;
      const cells = row.cells.map((c, ci) =>
        ci === loc.ci ? { ...c, blocks: c.blocks.map((b, ii) => (ii === loc.ii ? updated : b)) } : c,
      );
      ops.push({ type: "setTableRow", tableId: table.id, rowIndex: loc.ri, row: { ...row, cells } });
    }
    // Keep the object selection (state.selection stays null) so the new control
    // chrome appears around the still-selected image.
    return tr(ops, state.selection, "command");
  };
}

const PLACEHOLDER_GRAY = "#767676";

/** The text colour of a paragraph's style. */
function styleColor(doc: EditorState["doc"], p: Paragraph): string {
  const styles = doc.stylesheet?.styles ?? [];
  let style = styles.find((s) => s.id === (p.style.namedStyle ?? doc.stylesheet?.defaultStyleId));
  for (let depth = 0; style && depth < 20; depth++) {
    if (style.char.color) return style.char.color;
    const basedOn = style.basedOn;
    style = styles.find((s) => s.id === basedOn);
  }
  // The style doesn't say, as in many Word files: the colour of most of its text.
  const letters = new Map<string, number>();
  for (const b of new Set<Block>([p, ...doc.blocks])) {
    if (b.kind !== "paragraph" || b.style.namedStyle !== p.style.namedStyle) continue;
    for (const { text, style: { color, link, sdtPath } } of b.runs) if (text && link === undefined && !sdtPath) letters.set(color, (letters.get(color) ?? 0) + text.length);
  }
  return [...letters].sort((a, b) => b[1] - a[1])[0]?.[0] ?? "#202124";
}

/** Replace a control's content with `text` (dropdown pick, date pick, first
 *  typed character into a placeholder). Clears the placeholder flag. */
export function setSdtContent(id: string, text: string, patch: Partial<SdtProps> = {}): Command {
  return (state) => {
    const props = state.doc.sdts?.[id];
    const range = findSdtRanges(state.doc, id)[0];
    if (!props || !range) return null;
    const block = blockById(state.doc, range.blockId);
    if (!block) return null;
    const was = styleAtRuns(block.runs, range.start + 1) ?? DEFAULT_CELL_CHAR;
    const had = textOfRuns(block.runs).slice(range.start, range.end);
    const empty = holdsEmptySdt(had, was);
    const base = empty ? filledSdtStyle(was) : was;
    // Preserve the control's full ancestry up to and including `id`.
    const path = ancestryThrough(base.sdtPath, id) ?? [id];
    // What replaces a placeholder looks like the text of its paragraph; a placeholder is gray.
    const filling = props.placeholder === true && patch.placeholder !== true && !isFormField(props);
    const emptied = patch.placeholder === true && !isFormField(props);
    const style: CharStyle = { ...base, color: filling ? styleColor(state.doc, block) : emptied ? PLACEHOLDER_GRAY : base.color, sdtPath: path };
    if (filling && style.charStyleId === "PlaceholderText") delete style.charStyleId;
    const ops: Op[] = [
      { type: "deleteRange", blockId: range.blockId, start: range.start, end: range.end },
      { type: "insertText", at: { blockId: range.blockId, offset: range.start }, text, style },
      { type: "setSdtProps", id, props: { ...props, placeholder: false, ...(filling && !empty ? { prompt: had } : {}), ...patch } },
    ];
    return tr(ops, caret(range.blockId, range.start + text.length), "command");
  };
}

export function toggleSdtCheckbox(id: string): Command {
  return (state) => {
    const props = state.doc.sdts?.[id];
    if (!props || props.type !== "checkbox" || props.lockContent) return null;
    const checked = !(props.checked ?? false);
    return setSdtContent(id, checked ? "☒" : "☐", { checked })(state);
  };
}

/** Replace a control's whole content with an edited fragment (the inspector's
 *  Save). Reuses insertFragment over the control's span so single- and
 *  multi-paragraph (body) controls both work; every inserted run is re-tagged
 *  with the sdtId so the control's membership survives. Returns null when the
 *  span can't be structurally replaced (e.g. multi-paragraph inside a cell). */
export function replaceSdtContent(id: string, fragment: DocFragment): Command {
  return (state) => {
    const props = state.doc.sdts?.[id];
    const ranges = findSdtRanges(state.doc, id);
    if (!props || ranges.length === 0) return null;
    const first = ranges[0]!;
    const last = ranges[ranges.length - 1]!;
    // The ancestry the replaced content must carry (through `id`), read from the
    // control's existing first run.
    const origBlock = blockById(state.doc, first.blockId);
    const baseStyle = origBlock ? styleAtRuns(origBlock.runs, first.start + 1) : undefined;
    const path = ancestryThrough(baseStyle?.sdtPath, id) ?? [id];
    const tagged: DocFragment = {
      inline: fragment.inline,
      blocks: fragment.blocks.map((b) => ({
        style: b.style,
        runs: b.runs.map((r) => ({ text: r.text, style: { ...r.style, sdtPath: path } })),
      })),
    };
    const spanState: EditorState = {
      ...state,
      selection: {
        anchor: { blockId: first.blockId, offset: first.start },
        focus: { blockId: last.blockId, offset: last.end },
      },
    };
    const inner = insertFragment(tagged)(spanState);
    if (!inner) return null;
    // Editing real content clears the gray placeholder flag.
    const ops = props.placeholder
      ? [...inner.ops, { type: "setSdtProps" as const, id, props: { ...props, placeholder: false } }]
      : inner.ops;
    return { ops, selectionAfter: inner.selectionAfter, origin: "command" };
  };
}

/** Replace a BLOCK-LEVEL control's whole block span (paragraphs, images,
 *  tables, blank lines) with a new block list — the inspector's Save for
 *  controls whose content holds objects that insertFragment can't round-trip.
 *  Paragraph runs are re-tagged with the sdtId (so the control survives) and
 *  given fresh ids; image/table blocks are inserted verbatim. The span is
 *  forced to begin and end with a tagged paragraph so findSdtRanges recovers
 *  the full extent next time (objects at the very edges would otherwise be
 *  clipped out of the control). */
export function replaceSdtBlockSpan(id: string, blocks: Block[]): Command {
  return (state) => {
    const props = state.doc.sdts?.[id];
    const ranges = findSdtRanges(state.doc, id);
    if (!props || ranges.length === 0) return null;
    const first = containerOf(state.doc, ranges[0]!.blockId);
    const last = containerOf(state.doc, ranges[ranges.length - 1]!.blockId);
    if (!first || !last || first.where !== last.where) return null;
    const where = first.where;
    const span = containerBlocks(state.doc, where);
    const lo = first.index;
    const hi = last.index;
    if (lo > hi || lo < 0 || hi >= span.length) return null;

    const baseStyle: CharStyle =
      styleAtRuns((span[lo] as Paragraph).runs ?? [], ranges[0]!.start + 1) ?? DEFAULT_CELL_CHAR;
    // Block-level control membership lives on Block.sdtPath; preserve ancestry through `id`.
    const blockPath = ancestryThrough((span[lo] as Block).sdtPath, id) ?? [id];
    const taggedPara = (p: Paragraph): Paragraph => ({
      kind: "paragraph",
      id: freshBlockId(),
      revision: 0,
      style: p.style,
      // Runs keep their own inline sdt ancestry; the block carries the block-level path.
      runs: p.runs.length > 0 ? p.runs.map((r) => ({ text: r.text, style: r.style })) : [{ text: "", style: baseStyle }],
      sdtPath: blockPath,
    });
    const emptyTagged = (): Paragraph =>
      taggedPara({ kind: "paragraph", id: "", revision: 0, runs: [], style: (span[lo] as Paragraph).style });

    const fresh: Block[] = blocks.map((b) =>
      b.kind === "paragraph" ? taggedPara(b) : { ...b, sdtPath: blockPath },
    );
    // Guarantee tagged-paragraph bookends.
    if (fresh.length === 0 || fresh[0]!.kind !== "paragraph") fresh.unshift(emptyTagged());
    if (fresh[fresh.length - 1]!.kind !== "paragraph") fresh.push(emptyTagged());

    const ops: Op[] = [];
    for (let i = hi; i >= lo; i--) ops.push({ type: "removeBlock", blockId: span[i]!.id });
    fresh.forEach((b, k) => ops.push({ type: "insertBlock", index: lo + k, block: b, where }));
    if (props.placeholder) ops.push({ type: "setSdtProps", id, props: { ...props, placeholder: false } });

    const firstPara = fresh.find((b) => b.kind === "paragraph")!;
    return { ops, selectionAfter: caret(firstPara.id, 0), origin: "command" };
  };
}

/** Replace a CELL-HOSTED control's content in place, one tagged range at a time.
 *  Used when the control's ranges span multiple table cells (insertFragment can't
 *  replace a cross-cell selection). `runsPerRange[i]` is the new content for the
 *  i-th range in findSdtRanges order; a missing entry leaves that range as-is.
 *  Runs are re-tagged with the sdtId; the table grid (cells, rows) is untouched. */
export function replaceSdtCellContent(id: string, runsPerRange: Run[][]): Command {
  return (state) => {
    const props = state.doc.sdts?.[id];
    const ranges = findSdtRanges(state.doc, id);
    if (!props || ranges.length === 0) return null;

    // Group by block; within a block rewrite high→low so earlier offsets stay valid.
    const byBlock = new Map<string, { idx: number; r: SdtRange }[]>();
    ranges.forEach((r, idx) => {
      const list = byBlock.get(r.blockId) ?? [];
      list.push({ idx, r });
      byBlock.set(r.blockId, list);
    });
    const ops: Op[] = [];
    for (const [blockId, list] of byBlock) {
      const block = blockById(state.doc, blockId);
      if (!block) continue;
      list.sort((a, b) => b.r.start - a.r.start);
      for (const { idx, r } of list) {
        const provided = runsPerRange[idx];
        if (provided === undefined) continue; // untouched range
        const base = styleAtRuns(block.runs, r.start + 1) ?? styleAtRuns(block.runs, r.start) ?? DEFAULT_CELL_CHAR;
        // Preserve the inline control's full ancestry up to and including `id`.
        const path = ancestryThrough(base.sdtPath, id) ?? [id];
        // The inspector has no font UI, so typography (family/size/color) stays
        // the cell's own; only the inline toggles the user can flip (B/I/U via
        // contentEditable, links) ride over from the edited runs.
        let runs: Run[] = provided.map((rn) => ({
          text: rn.text,
          style: {
            ...base,
            bold: rn.style.bold,
            italic: rn.style.italic,
            underline: rn.style.underline,
            strikethrough: rn.style.strikethrough,
            verticalAlign: rn.style.verticalAlign,
            highlightColor: rn.style.highlightColor,
            link: rn.style.link,
            sdtPath: path,
          },
        }));
        if (runs.length === 0 || runs.every((rn) => rn.text.length === 0)) {
          runs = [{ text: "", style: { ...base, sdtPath: path } }];
        }
        ops.push({ type: "deleteRange", blockId, start: r.start, end: r.end });
        ops.push({ type: "insertRuns", at: { blockId, offset: r.start }, runs });
      }
    }
    if (ops.length === 0) return null;
    if (props.placeholder) ops.push({ type: "setSdtProps", id, props: { ...props, placeholder: false } });
    const f = ranges[0]!;
    return { ops, selectionAfter: caret(f.blockId, f.start), origin: "command" };
  };
}

/** Remove the control: strip the run markers; optionally delete its content. */
export function removeContentControl(id: string, deleteContents: boolean): Command {
  return (state) => {
    const props = state.doc.sdts?.[id];
    if (!props || props.lockControl) return null;
    const ranges = findSdtRanges(state.doc, id);
    const ops: Op[] = [];
    // Back-to-front so earlier offsets stay valid when deleting.
    for (const r of [...ranges].reverse()) {
      if (deleteContents) {
        ops.push({ type: "deleteRange", blockId: r.blockId, start: r.start, end: r.end });
      } else {
        const block = blockById(state.doc, r.blockId)!;
        // Remove just THIS id from each run's path, preserving any outer/inner controls.
        // (Removing a block-level control's Block.sdtPath interactively is a v1
        // follow-up — block controls are import/inspector-driven.)
        const runs = mapRunStylesInRange(block.runs, r.start, r.end, (s) => ({ ...s, sdtPath: removeSdt(s.sdtPath, id) }));
        ops.push({ type: "setRuns", blockId: r.blockId, runs });
      }
    }
    // Block-level IMAGE controls (created by wrapImageInContentControl) carry the id
    // on Block.sdtPath, which findSdtRanges (paragraph-runs only) can't see — strip
    // it from the image block itself, else it would point at a now-deleted control.
    if (!deleteContents) {
      const stripImage = (img: ImageBlock): ImageBlock => {
        const path = removeSdt(img.sdtPath, id); // undefined once the path is empty
        const next: ImageBlock = { ...img, revision: img.revision + 1 };
        if (path) next.sdtPath = path;
        else delete next.sdtPath;
        return next;
      };
      state.doc.blocks.forEach((b, bi) => {
        if (b.kind === "image" && b.sdtPath?.includes(id)) {
          ops.push({ type: "removeBlock", blockId: b.id });
          ops.push({ type: "insertBlock", index: bi, block: stripImage(b), where: "body" });
        } else if (b.kind === "table") {
          b.rows.forEach((row, ri) => {
            if (!row.cells.some((c) => c.blocks.some((cb) => cb.kind === "image" && cb.sdtPath?.includes(id)))) return;
            const cells = row.cells.map((c) => ({
              ...c,
              blocks: c.blocks.map((cb) => (cb.kind === "image" && cb.sdtPath?.includes(id) ? stripImage(cb) : cb)),
            }));
            ops.push({ type: "setTableRow", tableId: b.id, rowIndex: ri, row: { ...row, cells } });
          });
        }
      });
    }
    ops.push({ type: "setSdtProps", id, props: null });
    const first = ranges[0];
    return tr(
      ops,
      first ? caret(first.blockId, first.start) : state.selection,
      "command",
    );
  };
}

// ---------------------------------------------------------------------------
// Footnotes — the ref run's TEXT is its number; inserting renumbers every
// later ref in the same transaction, so model text and the page-bottom note
// markers (which echo the ref text) can never disagree.

export function insertFootnoteCmd(): Command {
  return inTextOnly("footnote", (state) => {
    const sel = state.selection;
    if (!sel || !isCollapsed(sel)) return null;
    const at = withSelectionDeleted(state)?.at ?? sel.focus; // not within a number
    const loc = locateParagraph(state.doc, at.blockId);
    // Body paragraphs OR body table cells — not header/footer bands or notes.
    if (loc?.kind !== "top" && !(loc?.kind === "cell" && loc.where === "body")) return null;

    const body = bodyParagraphs(state.doc);
    const refs = noteRefsIn(body, "footnoteRef").filter(isCounted);
    const orderOf = (blockId: string): number => body.findIndex((p) => p.id === blockId);
    const caretOrder = orderOf(at.blockId);
    let idx = 0;
    while (idx < refs.length) {
      const r = refs[idx]!;
      const ro = orderOf(r.para.id);
      if (ro < caretOrder || (ro === caretOrder && r.offset < at.offset)) idx++;
      else break;
    }
    const newNumber = idx + 1;

    const ops = numberOps(refs.slice(idx), (_, i) => String(newNumber + 1 + i));

    const noteId = `fn_${freshBlockId()}`;
    const block = blockById(state.doc, at.blockId)!;
    const inherited = styleBehind(state.doc, block, block.runs, at.offset) ?? DEFAULT_CELL_CHAR;
    ops.push({
      type: "insertText",
      at,
      text: String(newNumber),
      style: { ...inherited, verticalAlign: "super", footnoteRef: noteId, link: undefined },
    });
    const notePara: Paragraph = {
      kind: "paragraph",
      id: freshBlockId(),
      revision: 0,
      runs: [{ text: "", style: { ...inherited, fontSizePx: 12, verticalAlign: undefined, link: undefined } }],
      style: { align: "left", lineHeight: 1.4, spaceBeforePx: 0, spaceAfterPx: 2, indentFirstLinePx: 0, indentLeftPx: 0 },
    };
    ops.push({ type: "setFootnote", noteId, paras: [notePara] });
    // Word drops the caret into the new note for immediate typing.
    return tr(ops, caret(notePara.id, 0), "command");
  });
}

// ---------------------------------------------------------------------------
// Endnotes — identical machinery to footnotes (the ref run's TEXT is its
// number; inserting renumbers every later ref in the same transaction), but the
// note body lives in Document.endnotes and lays out at the document end.

export function insertEndnoteCmd(): Command {
  return inTextOnly("endnote", (state) => {
    const sel = state.selection;
    if (!sel || !isCollapsed(sel)) return null;
    const at = withSelectionDeleted(state)?.at ?? sel.focus; // not within a number
    const loc = locateParagraph(state.doc, at.blockId);
    // Body paragraphs OR body table cells — not header/footer bands or notes.
    if (loc?.kind !== "top" && !(loc?.kind === "cell" && loc.where === "body")) return null;

    const body = bodyParagraphs(state.doc);
    const refs = noteRefsIn(body, "endnoteRef").filter(isCounted);
    const orderOf = (blockId: string): number => body.findIndex((p) => p.id === blockId);
    const caretOrder = orderOf(at.blockId);
    let idx = 0;
    while (idx < refs.length) {
      const r = refs[idx]!;
      const ro = orderOf(r.para.id);
      if (ro < caretOrder || (ro === caretOrder && r.offset < at.offset)) idx++;
      else break;
    }
    const newNumber = idx + 1;

    const ops = numberOps(refs.slice(idx), (_, i) => String(newNumber + 1 + i));

    const noteId = `en_${freshBlockId()}`;
    const block = blockById(state.doc, at.blockId)!;
    const inherited = styleBehind(state.doc, block, block.runs, at.offset) ?? DEFAULT_CELL_CHAR;
    const baseNoteStyle = { ...inherited, verticalAlign: undefined, link: undefined };
    ops.push({
      type: "insertText",
      at,
      text: String(newNumber),
      style: { ...baseNoteStyle, verticalAlign: "super", endnoteRef: noteId },
    });
    const notePara: Paragraph = {
      kind: "paragraph",
      id: freshBlockId(),
      revision: 0,
      runs: [{ text: "", style: { ...baseNoteStyle, fontSizePx: 12 } }],
      style: { align: "left", lineHeight: 1.4, spaceBeforePx: 0, spaceAfterPx: 2, indentFirstLinePx: 0, indentLeftPx: 0 },
    };
    ops.push({ type: "setEndnote", noteId, paras: [notePara] });
    // Word drops the caret into the new note for immediate typing.
    return tr(ops, caret(notePara.id, 0), "command");
  });
}

/** Delete a footnote/endnote by id: drop its superscript marker run from the host
 *  paragraph, delete the note body (`setFootnote`/`setEndnote` with no paras), and
 *  renumber every remaining ref of the same kind in one transaction — mirroring the
 *  insert commands' renumber pass in reverse. Drives the note context toolbar's
 *  Delete action. No-op if the note doesn't exist. */
export function deleteNoteCmd(kind: "footnote" | "endnote", noteId: string): Command {
  return (state) => {
    const doc = state.doc;
    const registry = kind === "footnote" ? doc.footnotes : doc.endnotes;
    if (!registry?.[noteId]) return null;
    const refKey = kind === "footnote" ? "footnoteRef" : "endnoteRef";
    const noteOp = (id: string, paras: Paragraph[] | null): Op =>
      kind === "footnote" ? { type: "setFootnote", noteId: id, paras } : { type: "setEndnote", noteId: id, paras };

    // Every ref of this kind, document order (body + cell paragraphs).
    const refs = noteRefsIn(bodyParagraphs(doc), refKey);
    const target = refs.find((r) => r.id === noteId);
    // Orphan body (marker already gone) — just drop the dangling body.
    if (!target) return tr([noteOp(noteId, null)], state.selection ?? null, "command");
    if (state.review) {
      // Suggested, it goes with its mark, as when that is deleted in the text.
      const [mark] = unstruck({ start: target.offset, end: target.offset + target.run.text.length }, struckIn(state.review, target.para.id));
      return mark ? tr([{ type: "deleteRange", blockId: target.para.id, ...mark }], caret(target.para.id, mark.start), "command") : null;
    }

    const kept = refs.filter((r) => r.id !== noteId && isCounted(r));
    const ops = numberOps(refs, (r) => (r.id === noteId ? "" : isCounted(r) ? String(kept.indexOf(r) + 1) : r.run.text));
    ops.push(noteOp(noteId, null));
    // Collapse the caret to where the marker was.
    return tr(ops, caret(target.para.id, target.offset), "command");
  };
}

/** Ctrl+Enter: split at the caret; the new paragraph starts a fresh page. */
export function insertPageBreak(): Command {
  return inTextOnly("pageBreak", (state) => {
    const base = withSelectionDeleted(state);
    if (!base) return null;
    if (isInCell(state.doc, base.at.blockId)) return null; // no page breaks inside cells
    const newBlockId = freshBlockId();
    const block = blockById(state.doc, base.at.blockId) ?? undefined;
    base.ops.push({ type: "splitParagraph", at: base.at, newBlockId, ...secondHalf(block) }, ...splitBreakOps(block, newBlockId));
    base.ops.push({ type: "setParaStyle", blockId: newBlockId, patch: { pageBreakBefore: true } });
    return tr(base.ops, caret(newBlockId, 0), "command");
  });
}

/** Ctrl+Shift+Enter: split; the new paragraph starts the next newspaper column
 *  (a layout no-op in single-column sections, exactly like Word). */
export function insertColumnBreak(): Command {
  return inTextOnly("columnBreak", (state) => {
    const base = withSelectionDeleted(state);
    if (!base) return null;
    if (isInCell(state.doc, base.at.blockId)) return null;
    const newBlockId = freshBlockId();
    const block = blockById(state.doc, base.at.blockId) ?? undefined;
    base.ops.push({ type: "splitParagraph", at: base.at, newBlockId, ...secondHalf(block) }, ...splitBreakOps(block, newBlockId));
    base.ops.push({ type: "setParaStyle", blockId: newBlockId, patch: { columnBreakBefore: true } });
    return tr(base.ops, caret(newBlockId, 0), "command");
  });
}

export function toggleCharStyle(
  key: "bold" | "italic" | "underline" | "strikethrough" | "caps" | "smallCaps" | "doubleStrikethrough",
): Command {
  return (state) => {
    const sel = state.selection;
    if (!sel || isCollapsed(sel)) return null; // pending typing-style: milestone 5
    const [from, to] = orderedRange(state, sel);
    const blocks = paragraphsOf(state.doc);
    const fi = blockIndexOf(state.doc, from.blockId);
    const ti = blockIndexOf(state.doc, to.blockId);

    // Toggle semantics: if every covered character already has the style, remove
    // it; otherwise apply it (Word behavior).
    const segments: { block: Paragraph; start: number; end: number }[] = [];
    for (let i = fi; i <= ti; i++) {
      const block = blocks[i]!;
      const len = textOfRuns(block.runs).length;
      const start = i === fi ? from.offset : 0;
      const end = i === ti ? to.offset : len;
      if (end > start) segments.push({ block, start, end });
    }
    if (segments.length === 0) return null;
    const allSet = segments.every((s) =>
      sliceRuns(s.block.runs, s.start, s.end).every((r) => r.style[key]),
    );
    const patch: Partial<CharStyle> = { [key]: !allSet };

    const ops: Op[] = segments.map((s) => ({
      type: "setRuns",
      blockId: s.block.id,
      runs: applyStylePatchToRuns(s.block.runs, s.start, s.end, patch),
    }));
    return tr(ops, sel, "command"); // selection is preserved (lengths unchanged)
  };
}

/** A structured region the caret sits inside that insert-at-caret must NOT split:
 *  a TOC, a block-level field, or a block-level content control (SDT). Returns a
 *  stable key — contiguous blocks sharing it form the region — or null. Inline
 *  (run-level) field/SDT membership is handled separately by `caretInlineFieldKey`.
 *  (A2 — splitting one of these corrupts it, as reproduced live for the TOC.) */
function protectedBlockKey(doc: EditorState["doc"], block: Block): string | null {
  if (block.kind === "paragraph") {
    // A populated TOC's entries carry `tocEntry`; an empty/placeholder TOC is just
    // the `tocAnchorBlockId` paragraph — treat both as one "toc" region.
    if (block.style.tocEntry) return `toc${block.style.tocEntry.tocId ?? ""}`;
    if (doc.tocAnchorBlockId !== undefined && block.id === doc.tocAnchorBlockId) return "toc";
  }
  if (block.fieldId !== undefined) return "field:" + block.fieldId;
  const sdt = block.sdtPath;
  if (sdt && sdt.length > 0) return "sdt:" + sdt[0];
  return null;
}

/** The run covering the character at `charIndex` (0-based) in a paragraph, or null
 *  when out of range. */
function runAtCharIndex(runs: Run[], charIndex: number): Run | null {
  if (charIndex < 0) return null;
  let acc = 0;
  for (const r of runs) {
    const len = r.text.length;
    if (charIndex < acc + len) return r;
    acc += len;
  }
  return null;
}

/** The inline field/SDT the caret is strictly INSIDE, or null. The caret is inside
 *  a field when the characters on BOTH sides of it belong to the same field/SDT —
 *  so a caret at a field's outer edge (where a split is safe) is NOT flagged. (A2) */
function caretInlineFieldKey(block: Block, offset: number): string | null {
  if (block.kind !== "paragraph") return null;
  const keyOf = (r: Run | null): string | null =>
    r?.style.fieldId !== undefined
      ? "field:" + r.style.fieldId
      : r?.style.sdtPath && r.style.sdtPath.length > 0
        ? "sdt:" + r.style.sdtPath[0]
        : null;
  const before = keyOf(runAtCharIndex(block.runs, offset - 1));
  const after = keyOf(runAtCharIndex(block.runs, offset));
  return before !== null && before === after ? before : null;
}

/** Whether `next` is more text of the same kind as `here`, and not a heading or the start of a page. */
const goesOn = ({ style: here }: Paragraph, { style: next }: Paragraph): boolean =>
  here.namedStyle === next.namedStyle && !next.pageBreakBefore && !next.columnBreakBefore && !here.list === !next.list;

/** Insert an atomic block (image/shape/table/equation) at a collapsed top-level
 *  caret: split the paragraph there and slot the block between head and tail. When
 *  the caret sits inside a field/TOC/SDT, splitting would corrupt it (A2), so the
 *  block is REDIRECTED to just after the whole region instead of splitting the flow. */
function insertBlockAtCaret(state: EditorState, makeBlock: () => Block): Transaction | null {
  const sel = state.selection;
  // It takes the place of a template's placeholder.
  const temporary = selectedTemporary(state);
  if (temporary) {
    const { block, start, end } = temporary;
    const taken: Op = { type: "deleteRange", blockId: block.id, start, end };
    const made = insertBlockAtCaret({ ...state, doc: applyOp(state.doc, taken).doc, selection: caret(block.id, start) }, makeBlock);
    return made && { ...made, ops: [taken, ...made.ops] };
  }
  if (!sel || !isCollapsed(sel)) return null;
  const at = sel.focus;
  const found = containerOf(state.doc, at.blockId);
  if (!found) return null; // inside a cell
  const blocks = containerBlocks(state.doc, found.where);
  const bi = found.index;
  const inBand = found.where !== "body" ? { where: found.where } : {};
  let block = makeBlock();
  const here = blocks[bi]!;
  if (here.kind === "paragraph" && block.kind !== "table" && block.kind !== "paragraph" && block.kind !== "custom") block = { ...block, ...insertedSpacing(here) };

  // A2 guard: never split a field/TOC/SDT — insert past the end of the region.
  const regionKey = protectedBlockKey(state.doc, blocks[bi]!) ?? caretInlineFieldKey(blocks[bi]!, at.offset);
  if (regionKey !== null) {
    let end = bi;
    while (end + 1 < blocks.length && protectedBlockKey(state.doc, blocks[end + 1]!) === regionKey) end++;
    const after = blocks[end + 1];
    // Land the caret at the start of the body paragraph after the region. If the region
    // ends the document, or the next block isn't a paragraph (a table/image/shape can't
    // hold a text caret), keep the caret where it was — the block still lands correctly.
    const nextSel = after?.kind === "paragraph" ? caret(after.id, 0) : sel;
    return tr([{ type: "insertBlock", index: end + 1, block, ...inBand }], nextSel, "command");
  }
  // An empty line above it would only push the text of every page down.
  if (inBand.where && at.offset === 0) return tr([{ type: "insertBlock", index: bi, block, ...inBand }], sel, "command");

  // A picture or table at the start of a paragraph goes in front of it, without an empty line, and
  // takes the place of an empty one. After a table that stays where no such text follows, as at the end of a chapter:
  // there would be no place to go on writing. A break before the paragraph has to stay before it: split there.
  // So does a table at the very start, to have a line above, and after a table, which it would join.
  const inFront = block.kind === "image" || (block.kind === "table" && bi > 0 && blocks[bi - 1]!.kind !== "table");
  if (inFront && at.offset === 0 && here.kind === "paragraph" && !here.style.pageBreakBefore && !here.style.columnBreakBefore) {
    const next = blocks[bi + 1];
    const front: Op = { type: "insertBlock", index: bi, block };
    if (textOfRuns(here.runs) !== "" || here.style.sectionBreak || next?.kind !== "paragraph" || (block.kind === "table" && !goesOn(here, next))) return tr([front], sel, "command");
    return tr([{ type: "removeBlock", blockId: here.id }, front], caret(next.id, 0), "command");
  }

  const tailId = freshBlockId();
  const ops: Op[] = [
    { type: "splitParagraph", at, newBlockId: tailId, ...secondHalf(blocks[bi]) },
    ...splitBreakOps(blocks[bi], tailId),
    { type: "insertBlock", index: bi + 1, block, ...inBand },
  ];
  return tr(ops, caret(tailId, 0), "command");
}

export function insertImage(src: string, widthPx: number, heightPx: number, mediaId?: string): Command {
  return (state) =>
    insertBlockAtCaret(state, () => {
      const img: ImageBlock = {
        kind: "image",
        id: freshBlockId(),
        revision: 0,
        src,
        widthPx,
        heightPx,
        align: "center",
      };
      // Content address (sha256) so the bytes survive serialize/export and resolve
      // from the shared media store after a commit-back from a child document.
      if (mediaId) img.mediaId = mediaId;
      return img;
    });
}

/** Puts another picture where this one is, as wide as it was and as high as the new one's own
 *  proportions make that, with the same wrapping. What told about the old picture goes with it. */
export function replaceImage(blockId: string, src: string, widthPx: number, heightPx: number, mediaId?: string): Command {
  return (state) => {
    const loc = locateImage(state.doc, blockId);
    if (!loc) return null;
    const { crop: _crop, alt: _alt, externalSrc: _from, mediaId: _media, drawingId: _drawing, ...kept } = loc.image;
    // A new id: a suggestion keeps the old picture, which is struck out, next to the new one.
    const image: ImageBlock = { ...kept, id: freshBlockId(), revision: 0, src, heightPx: Math.round((kept.widthPx * heightPx * 100) / widthPx) / 100 };
    if (mediaId) image.mediaId = mediaId;
    if (loc.kind === "top") {
      return tr([{ type: "removeBlock", blockId }, { type: "insertBlock", index: loc.index, block: image, where: loc.where }], state.selection, "command");
    }
    const table = state.doc.blocks[loc.bi] as TableBlock;
    const row = table.rows[loc.ri]!;
    const cells = row.cells.slice();
    cells[loc.ci] = { ...cells[loc.ci]!, blocks: cells[loc.ci]!.blocks.map((b) => (b.id === blockId ? image : b)) };
    return tr([{ type: "setTableRow", tableId: table.id, rowIndex: loc.ri, row: { ...row, cells } }], state.selection, "command");
  };
}

/** A caret right behind a selected picture, drawing, equation or other object, and behind its
 *  captions: where what is inserted goes. Where no paragraph follows, an empty one is added. */
export function caretBehindObject(objectId: string): Command {
  return (state) => {
    const top = containerOf(state.doc, objectId);
    let list: readonly Block[] = [];
    let at = -1;
    let put: (index: number, paragraph: Paragraph) => Op | null = () => null;
    if (top) {
      list = containerBlocks(state.doc, top.where);
      at = top.index;
      put = (index, block) => ({ type: "insertBlock", index, block, where: top.where });
    } else {
      for (const table of state.doc.blocks) {
        if (table.kind !== "table") continue;
        table.rows.forEach((row, rowIndex) =>
          row.cells.forEach((cell, ci) => {
            const i = cell.blocks.findIndex((b) => b.id === objectId);
            if (i < 0) return;
            list = cell.blocks;
            at = i;
            put = (index, paragraph) => {
              const cells = row.cells.slice();
              cells[ci] = { ...cell, blocks: [...cell.blocks.slice(0, index), paragraph, ...cell.blocks.slice(index)] };
              return { type: "setTableRow", tableId: table.id, rowIndex, row: { ...row, cells } };
            };
          }),
        );
      }
    }
    if (at < 0) return null;
    let next = at + 1;
    while (isCaption(list[next])) next++;
    const after = list[next];
    if (after?.kind === "paragraph") return tr([], caret(after.id, 0), "command");
    const paragraph: Paragraph = { kind: "paragraph", id: freshBlockId(), revision: 0, runs: [{ text: "", style: { ...DEFAULT_CHAR_STYLE } }], style: { ...DEFAULT_PARA_STYLE } };
    const op = put(next, paragraph);
    return op && tr([op], caret(paragraph.id, 0), "command");
  };
}

const isCaption = (b: Block | undefined): boolean => b?.kind === "paragraph" && /^caption$/i.test(b.style.namedStyle ?? "");

/** Default size for a freshly-inserted shape (px). A modest box the user resizes. */
export const SHAPE_DEFAULT_WIDTH_PX = 180;
export const SHAPE_DEFAULT_HEIGHT_PX = 120;

/** Insert a drawing shape (preset geometry) as its own block at the caret. Seeds a
 *  solid fill + solid outline so the shape is visible and immediately editable. A
 *  "line" preset gets no fill — OOXML prst="line" is the box diagonal, a stroke-only
 *  geometry — but keeps a full box so it stays selectable/resizable. The host may
 *  pass an explicit `shapeId` so it can select + reveal the new shape after dispatch
 *  (A1); omitted, one is minted. */
export function insertShape(preset: ShapePreset, shapeId?: string): Command {
  return (state) =>
    insertBlockAtCaret(state, (): ShapeBlock => {
      const shape: ShapeBlock = {
        kind: "shape",
        id: shapeId ?? freshBlockId(),
        revision: 0,
        geometry: { preset },
        widthPx: SHAPE_DEFAULT_WIDTH_PX,
        heightPx: SHAPE_DEFAULT_HEIGHT_PX,
        align: "left",
        stroke: { color: "#1f77b4", widthPt: 1 },
      };
      if (preset !== "line") shape.fill = { color: "#bcd6ef" };
      return shape;
    });
}

/** A fresh, empty text-box body: one empty paragraph (document-default styling) so
 *  a caret can land inside immediately and it exports as a wps:txbx carrying a
 *  single empty w:p — the shape of body the txbx round-trip already handles
 *  (issue #235). */
function emptyShapeTextBody(paraId: string): ShapeTextBody {
  return {
    blocks: [{
      kind: "paragraph",
      id: paraId,
      revision: 0,
      runs: [{ text: "", style: { ...DEFAULT_CHAR_STYLE } }],
      style: { ...DEFAULT_PARA_STYLE },
    }],
  };
}

/** Insert a TEXT BOX — a rectangle-geometry shape carrying an empty, editable text
 *  body — as its own block at the caret (Insert → Shapes → Text Box, issue #235).
 *  Unlike insertShape it seeds `text` with one empty paragraph so the host can drop
 *  the caret inside right away, and it round-trips as wps:txbx. A light fill + thin
 *  outline read like Word's default text box. The shape + first-paragraph ids are
 *  supplied by the caller so it can enter the new body deterministically after
 *  dispatch. */
export function insertTextBox(shapeId: string, paraId: string): Command {
  return (state) =>
    insertBlockAtCaret(state, (): ShapeBlock => ({
      kind: "shape",
      id: shapeId,
      revision: 0,
      geometry: { preset: "rect" },
      widthPx: SHAPE_DEFAULT_WIDTH_PX,
      heightPx: SHAPE_DEFAULT_HEIGHT_PX,
      align: "left",
      fill: { color: "#ffffff" },
      stroke: { color: "#1f77b4", widthPt: 1 },
      text: emptyShapeTextBody(paraId),
    }));
}

/** Start a text body on an existing text-LESS shape (the "Add text" gesture:
 *  double-click, right-click menu, or shape toolbar — issue #235). TOP-LEVEL only:
 *  a cell-nested shape's text box is not in the locatable paragraph space, so it
 *  stays read-only (#219/#230). No-op if the shape already carries a non-empty body
 *  or isn't a top-level shape. Reuses setShapeProps' `text` patch (whose inverse
 *  clears the body, so one undo removes it). */
export function addShapeText(blockId: string, paraId: string): Command {
  return (state) => {
    const loc = locateShape(state.doc, blockId);
    if (loc?.kind !== "top") return null;
    if (loc.block.text && loc.block.text.blocks.length > 0) return null;
    return tr([{ type: "setShapeProps", blockId, patch: { text: emptyShapeTextBody(paraId) } }], state.selection, "command");
  };
}

/** Insert a display equation as its own block at the caret, as large as the text there. */
export function insertEquation(equation: MathEquation): Command {
  return (state) => {
    const at = state.selection?.focus;
    const size = at && fieldBaseStyle(state.doc, at.blockId, at.offset)?.fontSizePx;
    return insertBlockAtCaret(state, (): EquationBlock => ({
      kind: "equation",
      id: freshBlockId(),
      revision: 0,
      equation,
      align: "center",
      ...(size ? { scale: Math.min(EQUATION_SCALE_MAX, Math.max(EQUATION_SCALE_MIN, size / EQUATION_DISPLAY_PX)) } : {}),
    }));
  };
}

/** Replace an existing display equation's MathML (the editor's Apply). */
export function editEquationCmd(blockId: string, equation: MathEquation): Command {
  return (state) => tr([{ type: "setEquation", blockId, equation }], state.selection, "command");
}

/** Set a display equation's horizontal alignment (left / center / right).
 *  Container-aware: resolves equations in the body, header/footer bands, or
 *  table cells (cf. the cell-aware reducer op). */
export function setEquationAlignCmd(blockId: string, align: "left" | "center" | "right"): Command {
  return (state) => {
    if (!locateEquation(state.doc, blockId)) return null;
    return tr([{ type: "setEquationAlign", blockId, align }], state.selection, "command");
  };
}

/** Min/max uniform scale for a display equation (drag-to-resize). Keeps an
 *  equation readable at the small end and within a page at the large end. */
export const EQUATION_SCALE_MIN = 0.25;
export const EQUATION_SCALE_MAX = 4;

/** Set a display equation's uniform size multiplier (drag-to-resize, like an
 *  image). Clamps to [EQUATION_SCALE_MIN, EQUATION_SCALE_MAX]; a scale of ~1
 *  clears the field back to the default. Container-aware via locateEquation. */
export function setEquationScaleCmd(blockId: string, scale: number): Command {
  return (state) => {
    const loc = locateEquation(state.doc, blockId);
    if (!loc) return null;
    if (!Number.isFinite(scale)) return null;
    const clamped = Math.min(EQUATION_SCALE_MAX, Math.max(EQUATION_SCALE_MIN, scale));
    if (clamped === (loc.block.scale ?? 1)) return null; // no-op — don't dirty history
    return tr([{ type: "setEquationScale", blockId, scale: clamped }], state.selection, "command");
  };
}

/** Insert an inline equation (a single U+FFFC run carrying the MathML) at the
 *  caret, in the surrounding text style. Mirrors insertFieldCmd. */
export function insertInlineEquation(equation: MathEquation): Command {
  return (state) => {
    const base = withSelectionDeleted(state);
    if (!base) return null;
    const baseStyle = fieldBaseStyle(state.doc, base.at.blockId, base.at.offset);
    if (!baseStyle) return null;
    const runs: Run[] = [{ text: "￼", style: { ...baseStyle, equation: { ...equation, display: false } } }];
    base.ops.push({ type: "insertRuns", at: base.at, runs });
    return tr(base.ops, caret(base.at.blockId, base.at.offset + 1), "command");
  };
}

/** Replace an existing inline equation (the run at `blockId`/`offset`) with new
 *  MathML, preserving the run's surrounding style. */
export function editInlineEquationCmd(blockId: string, offset: number, equation: MathEquation): Command {
  return (state) => {
    const b = blockById(state.doc, blockId);
    if (!b || b.kind !== "paragraph") return null;
    // `offset` is the equation char's INDEX (the run AT it), not a caret position.
    const style = styleOfCharAt(b.runs, offset);
    if (!style?.equation) return null;
    const ops: Op[] = [
      { type: "deleteRange", blockId, start: offset, end: offset + 1 },
      { type: "insertRuns", at: { blockId, offset }, runs: [{ text: "￼", style: { ...style, equation: { ...equation, display: false } } }] },
    ];
    return tr(ops, caret(blockId, offset + 1), "command");
  };
}

/** Decode a symbol-font hex code point (OOXML w:sym/@w:char, usually a Private-Use
 *  value like "F0E0") to its glyph, so the inserted run paints in the symbol face.
 *  Falls back to the replacement char for an unparseable code so insertion never
 *  throws — mirrors the importer's symbolGlyph. */
function decodeSymbolGlyph(charHex: string): string {
  const cp = parseInt(charHex, 16);
  return Number.isFinite(cp) && cp > 0 && cp <= 0x10ffff ? String.fromCodePoint(cp) : "�";
}

/** Insert a symbol-font glyph at the caret (OOXML w:sym): a run whose `text` is the
 *  decoded glyph, `fontFamily` is the symbol font (so it paints correctly without
 *  consulting the marker), and `symbol` carries the font + upper-case hex code point
 *  for a faithful docx round-trip. Mirrors insertInlineEquation / insertFieldCmd. */
export function insertSymbolCmd(font: string, charHex: string): Command {
  return (state) => {
    const base = withSelectionDeleted(state);
    if (!base) return null;
    const baseStyle = fieldBaseStyle(state.doc, base.at.blockId, base.at.offset);
    if (!baseStyle) return null;
    const char = charHex.toUpperCase();
    const glyph = decodeSymbolGlyph(char);
    const runs: Run[] = [{ text: glyph, style: { ...baseStyle, fontFamily: `${font}, sans-serif`, symbol: { font, char } } }];
    base.ops.push({ type: "insertRuns", at: base.at, runs });
    return tr(base.ops, caret(base.at.blockId, base.at.offset + glyph.length), "command");
  };
}

/** Delete an inline equation (the single U+FFFC run at char index `offset`). */
export function removeInlineEquationCmd(blockId: string, offset: number): Command {
  return (state) => {
    const b = blockById(state.doc, blockId);
    if (!b || b.kind !== "paragraph") return null;
    if (!styleOfCharAt(b.runs, offset)?.equation) return null;
    return tr([{ type: "deleteRange", blockId, start: offset, end: offset + 1 }], caret(blockId, offset), "command");
  };
}

export function insertTable(rows: number, cols: number): Command {
  return (state) => {
    const sel = state.selection;
    if (!sel) return null;
    const block = blockById(state.doc, sel.focus.blockId);
    const style = (block ? styleBehind(state.doc, block, block.runs, sel.focus.offset) : undefined) ?? {
      fontFamily: "Georgia, serif",
      fontSizePx: 16,
      bold: false,
      italic: false,
      underline: false,
      strikethrough: false,
      color: "#202124",
    };
    const cellPara = (): Paragraph => ({
      kind: "paragraph",
      id: freshBlockId(),
      revision: 0,
      runs: [{ text: "", style }],
      style: {
        align: "left",
        lineHeight: 1.4,
        spaceBeforePx: 0,
        spaceAfterPx: 0,
        indentFirstLinePx: 0,
        indentLeftPx: 0,
      },
    });
    const table = withTableLines({
      kind: "table",
      id: freshBlockId(),
      revision: 0,
      rows: Array.from({ length: rows }, () => ({
        cells: Array.from({ length: cols }, () => ({ id: freshBlockId(), blocks: [cellPara()] })),
      })),
    });
    const done = insertBlockAtCaret(state, () => table);
    return done && { ...done, selectionAfter: caret(table.rows[0]!.cells[0]!.blocks[0]!.id, 0) };
  };
}

// ---------------------------------------------------------------------------
// Table structure commands — all act on the table cell containing the caret.

interface CellContext {
  table: TableBlock;
  where: Container;
  bi: number;
  ri: number;
  ci: number;
}

function cellContext(state: EditorState): CellContext | null {
  const sel = state.selection;
  if (!sel) return null;
  const loc = locateParagraph(state.doc, sel.focus.blockId);
  if (loc?.kind !== "cell") return null;
  return {
    table: containerBlocks(state.doc, loc.where)[loc.bi] as TableBlock,
    where: loc.where,
    bi: loc.bi,
    ri: loc.ri,
    ci: loc.ci,
  };
}

/** First caret-capable paragraph of a cell (cells may lead with images now). */
const firstCellPara = (cell: TableCell | undefined): Paragraph | undefined =>
  cell?.blocks.find((b): b is Paragraph => b.kind === "paragraph");

/** Carry a proto cell's VISUAL format (not its content, merges, or width) onto a
 *  freshly inserted cell, so a new row/column inherits the look of the row/column
 *  it grew from. Table-level defaults (borders/shading/cell margin) are baked onto
 *  every cell at import/build time, so without this a new cell falls back to the
 *  engine's bare defaults (light grid, no fill, default padding) instead of the
 *  table's. colSpan/rowSpan/preferredWidth are intentionally NOT copied. */
function cloneCellFormat(proto: TableCell | undefined): Partial<TableCell> {
  if (!proto) return {};
  const out: Partial<TableCell> = {};
  if (proto.shading !== undefined) out.shading = proto.shading;
  if (proto.borders !== undefined) out.borders = structuredClone(proto.borders);
  if (proto.margin !== undefined) out.margin = { ...proto.margin };
  if (proto.vAlign !== undefined) out.vAlign = proto.vAlign;
  if (proto.textDirection !== undefined) out.textDirection = proto.textDirection;
  if (proto.noWrap !== undefined) out.noWrap = proto.noWrap;
  if (proto.fitText !== undefined) out.fitText = proto.fitText;
  if (proto.hideMark !== undefined) out.hideMark = proto.hideMark;
  return out;
}

const DEFAULT_CELL_CHAR: CharStyle = {
  fontFamily: "Georgia, serif",
  fontSizePx: 14,
  bold: false,
  italic: false,
  underline: false,
  strikethrough: false,
  color: "#202124",
};

function emptyCellPara(proto: Paragraph | undefined): Paragraph {
  return {
    kind: "paragraph",
    id: freshBlockId(),
    revision: 0,
    runs: [{ text: "", style: proto?.runs[0]?.style ?? DEFAULT_CELL_CHAR }],
    style: proto
      ? { ...proto.style }
      : { align: "left", lineHeight: 1.35, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 },
  };
}

/** Where the caret's cell is in the table, counting what merged cells cover. */
const slotOf = ({ table, ri, ci }: CellContext): GridSlot | undefined =>
  buildTableGrid(table).slots[ri]?.find((s) => s?.ri === ri && s.ci === ci);

/** An empty cell for a new row or column, in the look of the one that it grows from. */
const emptyCellLike = (proto: TableCell | undefined): TableCell => ({
  id: freshBlockId(),
  blocks: [emptyCellPara(firstCellPara(proto))],
  ...cloneCellFormat(proto),
});

/** "Below" is under the first row of a cell that is merged over several, as in Word: the cell
 *  gets larger. Where every cell goes on there, the row wouldn't show, so it comes after them.
 *  The caret stays in its column, or goes to the start of the row to fill it in. */
export function insertTableRowCmd(side: "above" | "below", caretAt: "column" | "start" = "column"): Command {
  return (state) => {
    const ctx = cellContext(state);
    const slot = ctx && slotOf(ctx);
    if (!ctx || !slot) return null;
    const lines = linesOf(ctx.table.rows, "row");
    let rowIndex = side === "above" ? slot.originRow : slot.originRow + 1;
    if (side === "below") while (lines[rowIndex]?.every((c, i) => c === lines[rowIndex - 1]![i])) rowIndex++;
    const like = side === "above" ? rowIndex : rowIndex - 1;
    const [proto, beyond] = [lines[like]!, lines[side === "above" ? like - 1 : rowIndex]];
    // It leaves out the same columns at its start and end.
    const gaps = Object.entries(ctx.table.rows[like]!.props?.carried ?? {}).filter(([tag]) => /^w:(?:grid|w)(?:Before|After)$/.test(tag));
    const props = gaps.length > 0 ? { props: { carried: Object.fromEntries(gaps) } } : {};
    const cells = [...new Set(proto)].map((c): TableCell => {
      const colSpan = proto.filter((x) => x === c).length;
      return { ...emptyCellLike(c), ...(colSpan > 1 ? { colSpan } : {}) };
    });
    const ends = proto.filter((c, i) => c !== beyond?.[i]);
    const caretCell = cells[caretAt === "start" ? 0 : [...new Set(proto)].indexOf(ends.includes(slot.cell) ? slot.cell : ends[0])]!;
    return tr(
      [lineOpFor(ctx.table, { type: "insertTableRow", tableId: ctx.table.id, rowIndex, row: { cells, ...props } })],
      caret(caretCell.blocks[0]!.id, 0),
      "command",
    );
  };
}

export function insertTableColumnCmd(side: "left" | "right"): Command {
  return (state) => {
    const ctx = cellContext(state);
    const slot = ctx && slotOf(ctx);
    if (!ctx || !slot) return null;
    const colIndex = side === "left" ? slot.originCol : slot.originCol + slot.colSpan;
    const cells = linesOf(ctx.table.rows, "column")[side === "left" ? colIndex : colIndex - 1]!.map(emptyCellLike);
    return tr(
      [lineOpFor(ctx.table, { type: "insertTableColumn", tableId: ctx.table.id, colIndex, cells })],
      caret(cells[ctx.ri]!.blocks[0]!.id, 0),
      "command",
    );
  };
}

/** Caret target for after a whole table (or its last row/col) disappears. */
function caretAfterTable(state: EditorState, bi: number, where: Container = "body"): DocSelection | null {
  const blocks = containerBlocks(state.doc, where);
  const neighbor = blocks[bi + 1] ?? blocks[bi - 1];
  if (neighbor && neighbor.kind === "paragraph") return caret(neighbor.id, 0);
  return null;
}

/** Deletes the row in which the caret's cell begins, or all the columns that it is in, as Word
 *  does. If the cell goes on in the next row, it stays, with the caret; otherwise the caret goes
 *  to the cell before. */
function deleteLine(state: EditorState, axis: "row" | "column"): Transaction | null {
  const ctx = cellContext(state);
  const slot = ctx && slotOf(ctx);
  if (!ctx || !slot) return null;
  const { table } = ctx;
  const lines = linesOf(table.rows, axis);
  const count = axis === "row" ? 1 : slot.colSpan;
  if (lines.length <= count) return deleteTableCmd()(state);
  const [index, place] = axis === "row" ? [slot.originRow, slot.originCol] : [slot.originCol, slot.originRow];
  const beside = lines[index === 0 ? count : index - 1]!;
  const stays = axis === "row" && slot.rowSpan > 1;
  const caretPara = stays ? undefined : (firstCellPara(beside[place]) ?? firstCellPara(beside.find((c) => firstCellPara(c))));
  const ops: Op[] = [];
  for (let doc = state.doc, left = count; left > 0; left--) {
    const now = tableById(doc, table.id)!;
    const op = lineOpFor(now, axis === "row" ? { type: "removeTableRow", tableId: table.id, rowIndex: index } : { type: "removeTableColumn", tableId: table.id, colIndex: index });
    ops.push(op);
    doc = applyOp(doc, op).doc;
  }
  return tr(ops, caretPara ? caret(caretPara.id, 0) : state.selection, "command");
}

export function deleteTableRowCmd(): Command {
  return (state) => deleteLine(state, "row");
}

export function deleteTableColumnCmd(): Command {
  return (state) => deleteLine(state, "column");
}

/** Find a body- or band-level table by id (cell selections are body-only today,
 *  but a table can also live in a header/footer story). */
export function findTableById(doc: EditorState["doc"], tableId: string): { table: TableBlock; where: "body" | (typeof BAND_CONTAINERS)[number] } | null {
  for (const where of ["body", ...BAND_CONTAINERS] as const) {
    const t = containerListOf(doc, where).find((b): b is TableBlock => b.kind === "table" && b.id === tableId);
    if (t) return { table: t, where };
  }
  return null;
}

/** Resolve a rectangular cell range to act on: an explicit `override` (the modal
 *  passes the range it captured) or the live cell selection wins; otherwise a
 *  text selection straddling two cells of the same table is the rectangle
 *  between them. Returns grid-space coordinates. */
function cellRangeFromState(state: EditorState, override?: CellSelection | null): { table: TableBlock; rect: GridRect } | null {
  const cs = override ?? state.cellSelection;
  if (cs) {
    const found = findTableById(state.doc, cs.tableId);
    if (!found) return null;
    return { table: found.table, rect: { r0: cs.anchor.row, c0: cs.anchor.col, r1: cs.focus.row, c1: cs.focus.col } };
  }
  const sel = state.selection;
  if (!sel) return null;
  const a = locateParagraph(state.doc, sel.anchor.blockId);
  const f = locateParagraph(state.doc, sel.focus.blockId);
  if (a?.kind !== "cell" || f?.kind !== "cell" || a.where !== f.where || a.bi !== f.bi) return null;
  const table = containerBlocks(state.doc, a.where)[a.bi] as TableBlock;
  const grid = buildTableGrid(table);
  const oa = gridOriginOfCell(grid, a.ri, a.ci);
  const of = gridOriginOfCell(grid, f.ri, f.ci);
  if (!oa || !of) return null;
  return { table, rect: { r0: oa.row, c0: oa.col, r1: of.row, c1: of.col } };
}

/** A block is "blank" if it's an empty paragraph. Used to avoid stacking a pile
 *  of empty paragraphs when merging mostly-empty cells. */
const isBlankPara = (b: Block): boolean => b.kind === "paragraph" && b.runs.every((r) => r.text.length === 0);

/** Concatenate covered cells' content for a merge, dropping wholly-blank cells
 *  unless they're all blank (then keep the first cell's single paragraph). */
function mergedBlocks(cells: TableCell[]): Block[] {
  const nonBlank = cells.filter((c) => !c.blocks.every(isBlankPara));
  if (nonBlank.length === 0) return cells[0]!.blocks.slice(0, 1);
  return nonBlank.flatMap((c) => c.blocks);
}

/** Merge any rectangular block of cells (horizontal, vertical, or 2-D) into one
 *  spanning cell. The rectangle is normalized so it can't bisect an existing
 *  merged cell. Content concatenates into the top-left; styling follows it.
 *  Emitted as one setTableStructure op (multiple rows change), invertible. */
export function mergeCellsCmd(): Command {
  return (state) => {
    const range = cellRangeFromState(state);
    if (!range) return null;
    const grid = buildTableGrid(range.table);
    const rect = normalizeRect(grid, range.rect);
    if (rect.r0 === rect.r1 && rect.c0 === rect.c1) return null; // single cell — nothing to merge
    const topLeft = grid.slots[rect.r0]![rect.c0]?.cell;
    if (!topLeft) return null; // a row that is too short
    const colSpan = rect.c1 - rect.c0 + 1;
    const rowSpan = rect.r1 - rect.r0 + 1;
    const merged: TableCell = {
      id: topLeft.id,
      blocks: mergedBlocks(cellsInRect(grid, rect).map((s) => s.cell)),
      ...(colSpan > 1 ? { colSpan } : {}),
      ...(rowSpan > 1 ? { rowSpan } : {}),
      ...(topLeft.shading !== undefined ? { shading: topLeft.shading } : {}),
      ...(topLeft.borders !== undefined ? { borders: topLeft.borders } : {}),
      ...(topLeft.margin !== undefined ? { margin: topLeft.margin } : {}),
    };
    const rows = mergeRows(grid, rect, merged);
    const firstPara = firstCellPara(merged);
    return tr(
      [structureOp(range.table, rows)],
      firstPara ? caret(firstPara.id, 0) : null,
      "command",
    );
  };
}

/** The cell to unmerge: the top-left of an active cell selection, else the cell
 *  containing the caret. */
function unmergeTarget(state: EditorState): { table: TableBlock; row: number; col: number; cell: TableCell } | null {
  const cs = state.cellSelection;
  if (cs) {
    const found = findTableById(state.doc, cs.tableId);
    if (!found) return null;
    const grid = buildTableGrid(found.table);
    const rect = normalizeRect(grid, { r0: cs.anchor.row, c0: cs.anchor.col, r1: cs.focus.row, c1: cs.focus.col });
    const slot = grid.slots[rect.r0]?.[rect.c0];
    if (!slot) return null;
    return { table: found.table, row: slot.originRow, col: slot.originCol, cell: slot.cell };
  }
  const ctx = cellContext(state);
  if (!ctx) return null;
  const grid = buildTableGrid(ctx.table);
  const origin = gridOriginOfCell(grid, ctx.ri, ctx.ci);
  if (!origin) return null;
  return { table: ctx.table, row: origin.row, col: origin.col, cell: ctx.table.rows[ctx.ri]!.cells[ctx.ci]! };
}

/** Split a merged cell back into a 1x1 grid of cells (content stays in the
 *  top-left; the freed slots become empty cells). Works for colSpan, rowSpan,
 *  or both. */
export function unmergeCellCmd(): Command {
  return (state) => {
    const target = unmergeTarget(state);
    if (!target) return null;
    const { table, row, col, cell } = target;
    if ((cell.colSpan ?? 1) <= 1 && (cell.rowSpan ?? 1) <= 1) return null;
    const grid = buildTableGrid(table);
    const topLeft: TableCell = {
      id: cell.id,
      blocks: cell.blocks,
      ...(cell.shading !== undefined ? { shading: cell.shading } : {}),
      ...(cell.borders !== undefined ? { borders: cell.borders } : {}),
      ...(cell.margin !== undefined ? { margin: cell.margin } : {}),
    };
    const makeEmpty = (): TableCell => ({
      id: freshBlockId(),
      blocks: [emptyCellPara(firstCellPara(cell))],
      ...(cell.margin !== undefined ? { margin: cell.margin } : {}),
    });
    const rows = unmergeRows(grid, row, col, topLeft, makeEmpty);
    const caretPara = firstCellPara(cell);
    return tr(
      [structureOp(table, rows)],
      caretPara ? caret(caretPara.id, 0) : null,
      "command",
    );
  };
}

/** A setTableStructure op preserving the table's column fractions (cell merges
 *  and border edits never change the grid-column count). */
function structureOp(table: TableBlock, rows: TableRow[]): Op {
  return table.colFractions
    ? { type: "setTableStructure", tableId: table.id, rows, colFractions: table.colFractions }
    : { type: "setTableStructure", tableId: table.id, rows };
}

// ---------------------------------------------------------------------------
// Borders & shading (Word's "Borders and Shading")

/** Which roles of a cell-rectangle to target. Outer roles (top/right/bottom/
 *  left) are the selection's perimeter; insideH/insideV are the shared edges
 *  between selected cells. The modal's presets map onto these:
 *  All = every flag, Outside = the four sides, Inside = insideH+insideV, plus
 *  individual toggles. */
export interface BorderEdgeFlags {
  top?: boolean;
  right?: boolean;
  bottom?: boolean;
  left?: boolean;
  insideH?: boolean;
  insideV?: boolean;
}

/** Without what a file said of the continued cells of its merged ones: lines set here are for all of them. */
function withoutContinued(row: TableRow): TableRow {
  if (row.props?.carried?.["w:tr"] === undefined) return row;
  const { "w:tr": _, ...carried } = row.props.carried;
  return { ...row, props: { ...row.props, carried } };
}

/** Apply (spec) or clear (spec=null) borders on the targeted edges of every cell
 *  in the range. Each cell's physical edge is an OUTER edge when it lies on the
 *  selection perimeter and an INTERIOR edge otherwise, so the same flag set drives
 *  any cell shape (incl. merged cells spanning several grid tracks). Touched
 *  cells keep a present borders object (never reverting to the default grid). */
export function setCellsBordersCmd(spec: CellBorder | null, edges: BorderEdgeFlags, range?: CellSelection | null): Command {
  return (state) => {
    const found = cellRangeFromState(state, range);
    if (!found) return null;
    const grid = buildTableGrid(withTableLines(found.table));
    const rect = normalizeRect(grid, found.rect);
    let changed = false;
    const rows = rebuildRows(grid, (cell, s) => {
      const top = s.originRow;
      const bottom = s.originRow + s.rowSpan - 1;
      const left = s.originCol;
      const right = s.originCol + s.colSpan - 1;
      if (top < rect.r0 || bottom > rect.r1 || left < rect.c0 || right > rect.c1) return cell; // outside the rectangle
      const targetTop = top === rect.r0 ? edges.top : edges.insideH;
      const targetBottom = bottom === rect.r1 ? edges.bottom : edges.insideH;
      const targetLeft = left === rect.c0 ? edges.left : edges.insideV;
      const targetRight = right === rect.c1 ? edges.right : edges.insideV;
      if (!targetTop && !targetBottom && !targetLeft && !targetRight) return cell;
      const borders: CellBorders = { ...(cell.borders ?? {}) };
      const apply = (key: keyof CellBorders, on: boolean | undefined): void => {
        if (!on) return;
        if (spec) borders[key] = { ...spec };
        else delete borders[key];
      };
      apply("top", targetTop);
      apply("bottom", targetBottom);
      apply("left", targetLeft);
      apply("right", targetRight);
      changed = true;
      return { ...cell, borders };
    });
    if (!changed) return null;
    return tr([structureOp(found.table, rows.map(withoutContinued))], state.selection, "command");
  };
}

/** Set (fill) or clear (fill=null) the background shading of every cell in the
 *  range. */
export function setCellsShadingCmd(fill: string | null, range?: CellSelection | null): Command {
  return (state) => {
    const found = cellRangeFromState(state, range);
    if (!found) return null;
    const grid = buildTableGrid(found.table);
    const rect = normalizeRect(grid, found.rect);
    let changed = false;
    const rows = rebuildRows(grid, (cell, s) => {
      if (s.originRow < rect.r0 || s.originRow > rect.r1 || s.originCol < rect.c0 || s.originCol > rect.c1) return cell;
      changed = true;
      if (fill === null) {
        if (cell.shading === undefined) return cell;
        const { shading: _drop, ...rest } = cell;
        return rest;
      }
      return { ...cell, shading: fill };
    });
    if (!changed) return null;
    return tr([structureOp(found.table, rows)], state.selection, "command");
  };
}

export function deleteTableCmd(): Command {
  return (state) => {
    const ctx = cellContext(state);
    if (!ctx) return null;
    return tr(
      [{ type: "removeBlock", blockId: ctx.table.id }],
      caretAfterTable(state, ctx.bi, ctx.where),
      "command",
    );
  };
}

// ---------------------------------------------------------------------------
// Table styles — round-trippable TableStyle entities whose effective per-cell
// formatting is BAKED onto the cells (the engine reads concrete cell props).

/** Every TableBlock in the document body (recursing into cells). */
function allTables(blocks: Block[], out: TableBlock[] = []): TableBlock[] {
  for (const b of blocks) {
    if (b.kind === "table") {
      out.push(b);
      for (const row of b.rows) for (const cell of row.cells) allTables(cell.blocks, out);
    }
  }
  return out;
}

/** Apply a table style to the table at the caret: set the reference + default
 *  tblLook and bake the effective cell formatting. */
export function applyTableStyle(styleId: string): Command {
  return (state) => {
    const ctx = cellContext(state);
    if (!ctx) return null;
    const styles = state.doc.tableStyles ?? {};
    const style = styles[styleId];
    if (!style) return null;
    const overrides = ctx.table.condOverrides ?? DEFAULT_TBL_LOOK;
    const rows = bakeTableStyleRows(ctx.table, style, styles, overrides);
    const ops: Op[] = [
      { type: "setTableStyleRef", tableId: ctx.table.id, styleId, condOverrides: overrides },
      structureOp(ctx.table, rows),
    ];
    return tr(ops, state.selection, "command");
  };
}

/** Whether table style `id`'s basedOn ancestry includes `targetId` (cycle-guarded,
 *  like `resolveTableStyle`). */
function tableStyleChainIncludes(styles: Record<string, TableStyle>, id: string, targetId: string): boolean {
  const seen = new Set<string>();
  for (let cur = styles[id]; cur && !seen.has(cur.id); cur = cur.basedOn ? styles[cur.basedOn] : undefined) {
    if (cur.id === targetId) return true;
    seen.add(cur.id);
  }
  return false;
}

/** Create or replace a table style, then re-bake every table whose resolved style
 *  chain includes it — including tables referencing a style DERIVED from it via
 *  `basedOn`, whose baked cells would otherwise stay stale until reapplied.
 *  One undoable transaction (setTableStyleSheet + per-table structure ops). */
export function upsertTableStyle(style: TableStyle): Command {
  return (state) => {
    const styles = { ...(state.doc.tableStyles ?? {}), [style.id]: style };
    const ops: Op[] = [{ type: "setTableStyleSheet", tableStyles: styles }];
    for (const table of allTables(state.doc.blocks)) {
      if (!table.styleId) continue;
      const tableStyle = styles[table.styleId];
      if (!tableStyle || !tableStyleChainIncludes(styles, table.styleId, style.id)) continue;
      const overrides = table.condOverrides ?? DEFAULT_TBL_LOOK;
      // Bake with the table's OWN style (so its basedOn chain resolves correctly),
      // not the edited style — they differ for basedOn-derived references.
      ops.push(structureOp(table, bakeTableStyleRows(table, tableStyle, styles, overrides)));
    }
    return tr(ops, state.selection, "command");
  };
}

/** Delete a table style; referencing tables keep their baked cells as direct
 *  formatting but drop the reference. */
export function deleteTableStyle(styleId: string): Command {
  return (state) => {
    const styles = { ...(state.doc.tableStyles ?? {}) };
    if (!styles[styleId]) return null;
    delete styles[styleId];
    const ops: Op[] = [{ type: "setTableStyleSheet", tableStyles: styles }];
    for (const table of allTables(state.doc.blocks)) {
      if (table.styleId === styleId) ops.push({ type: "setTableStyleRef", tableId: table.id, styleId: null, condOverrides: null });
    }
    return tr(ops, state.selection, "command");
  };
}

// ---------------------------------------------------------------------------
// Image commands (target = the SELECTED object, passed in by the wiring layer)

/** Replace a registered custom block's `data` (undoable). Bumps the block's
 *  revision so only it re-lays-out/repaints. Powers async data (fetch → update). */
export function setCustomBlockData(
  blockId: string,
  data: unknown,
  origin: TransactionOrigin = "command",
): Command {
  return (state) => {
    if (!locateBlock(state.doc, blockId, "custom")) return null;
    return tr([{ type: "setCustomBlockData", blockId, data }], state.selection, origin);
  };
}

export function setImageProps(
  blockId: string,
  patch: ImagePropsPatch,
  origin: TransactionOrigin = "command",
): Command {
  return (state) => {
    // Cell-aware: images inside table cells (common in content-control report
    // templates) must resize/align too. The reducer's op already handles cells —
    // a top-level-only `doc.blocks` guard here was what made them inert.
    if (!locateImage(state.doc, blockId)) return null;
    return tr([{ type: "setImageProps", blockId, patch }], state.selection, origin);
  };
}

/** Set a drawing shape's props (size / align / fill / stroke). Cell-aware, like
 *  setImageProps: shapes in table cells resize + align through the reducer op. */
export function setShapeProps(
  blockId: string,
  patch: ShapePropsPatch,
  origin: TransactionOrigin = "command",
): Command {
  return (state) => {
    if (!locateShape(state.doc, blockId)) return null;
    return tr([{ type: "setShapeProps", blockId, patch }], state.selection, origin);
  };
}

/** Set (or clear, with `null`) the SELECTED image's crop insets (a:srcRect 0..1
 *  fractions). The interactive crop tool previews the new window purely in the DOM
 *  overlay and commits ONE op here on exit — same single-undo-step protocol as
 *  drag-to-resize. Reuses the `setImageProps` op (its inverse restores the prior
 *  crop), so no new op is needed. */
export function setImageCropCmd(
  blockId: string,
  crop: NonNullable<ImageBlock["crop"]> | null,
  origin: TransactionOrigin = "command",
): Command {
  return (state) => {
    if (!locateImage(state.doc, blockId)) return null;
    return tr([{ type: "setImageProps", blockId, patch: { crop } }], state.selection, origin);
  };
}

type ImageAnchor = NonNullable<ImageBlock["anchor"]>;

/** Anchor for an image OR shape being lifted out of the flow into the behind/front
 *  layer: keep its existing anchor (just flip the layer) or seed one at the margin.
 *  Shapes reuse ImageBlock's anchor shape verbatim (issue #217). */
function anchorFor(obj: { anchor?: ImageAnchor | undefined }, behind: boolean): ImageAnchor {
  return obj.anchor
    ? { ...obj.anchor, behind }
    : { behind, offsetXPx: 0, offsetYPx: 0, relFromH: "margin", relFromV: "paragraph" };
}

/** z extremes across every anchored image AND shape in the document (body + cells) —
 *  images and shapes share one stacking space, so "bring to front" lifts a shape
 *  above images too. */
function anchorZRange(doc: EditorState["doc"]): { min: number; max: number } {
  let min = 0;
  let max = 0;
  const walk = (blocks: Block[]): void => {
    for (const b of blocks) {
      if ((b.kind === "image" || b.kind === "shape") && b.anchor) {
        const z = b.anchor.z ?? 0;
        if (z < min) min = z;
        if (z > max) max = z;
      } else if (b.kind === "table") {
        for (const row of b.rows) for (const cell of row.cells) walk(cell.blocks);
      }
    }
  };
  walk(doc.blocks);
  return { min, max };
}

/** Toggle an image between the behind-text and in-front-of-text layers (lifting
 *  an in-line image into an anchored one). Clears `wrap` — the two are exclusive. */
export function setImageLayer(blockId: string, behind: boolean): Command {
  return (state) => {
    const loc = locateImage(state.doc, blockId);
    if (!loc) return null;
    const anchor = anchorFor(loc.image, behind);
    return tr([{ type: "setImageProps", blockId, patch: { anchor, wrap: null } }], state.selection, "command");
  };
}

/** Raise an image above every other object AND the text (in-front layer, top z). */
export function bringImageToFront(blockId: string): Command {
  return (state) => {
    const loc = locateImage(state.doc, blockId);
    if (!loc) return null;
    const anchor: ImageAnchor = { ...anchorFor(loc.image, false), z: anchorZRange(state.doc).max + 1 };
    return tr([{ type: "setImageProps", blockId, patch: { anchor, wrap: null } }], state.selection, "command");
  };
}

/** Drop an image below every other object AND the text (behind layer, bottom z). */
export function sendImageToBack(blockId: string): Command {
  return (state) => {
    const loc = locateImage(state.doc, blockId);
    if (!loc) return null;
    const anchor: ImageAnchor = { ...anchorFor(loc.image, true), z: anchorZRange(state.doc).min - 1 };
    return tr([{ type: "setImageProps", blockId, patch: { anchor, wrap: null } }], state.selection, "command");
  };
}

/** Reposition an anchored image to absolute anchor offsets (drag-move). Pass
 *  origin "transient" for the live drag preview and "command" for the committed
 *  drop — the same revert-then-commit dance as resize keeps a drag = one undo step. */
export function moveAnchoredImage(
  blockId: string,
  offsetXPx: number,
  offsetYPx: number,
  origin: TransactionOrigin = "command",
): Command {
  return (state) => {
    const loc = locateImage(state.doc, blockId);
    if (!loc?.image.anchor) return null; // only anchored (out-of-flow) images move
    const anchor: ImageAnchor = { ...loc.image.anchor, offsetXPx, offsetYPx };
    return tr([{ type: "setImageProps", blockId, patch: { anchor } }], state.selection, origin);
  };
}

/** Toggle a shape between the behind-text and in-front-of-text layers (lifting an
 *  in-flow shape into an anchored one). Clears `wrap` — the two are exclusive.
 *  Mirrors setImageLayer (issue #217). */
export function setShapeLayer(blockId: string, behind: boolean): Command {
  return (state) => {
    const loc = locateShape(state.doc, blockId);
    if (!loc) return null;
    const anchor = anchorFor(loc.block, behind);
    return tr([{ type: "setShapeProps", blockId, patch: { anchor, wrap: null } }], state.selection, "command");
  };
}

/** Raise a shape above every other object AND the text (in-front layer, top z). */
export function bringShapeToFront(blockId: string): Command {
  return (state) => {
    const loc = locateShape(state.doc, blockId);
    if (!loc) return null;
    const anchor: ImageAnchor = { ...anchorFor(loc.block, false), z: anchorZRange(state.doc).max + 1 };
    return tr([{ type: "setShapeProps", blockId, patch: { anchor, wrap: null } }], state.selection, "command");
  };
}

/** Drop a shape below every other object AND the text (behind layer, bottom z). */
export function sendShapeToBack(blockId: string): Command {
  return (state) => {
    const loc = locateShape(state.doc, blockId);
    if (!loc) return null;
    const anchor: ImageAnchor = { ...anchorFor(loc.block, true), z: anchorZRange(state.doc).min - 1 };
    return tr([{ type: "setShapeProps", blockId, patch: { anchor, wrap: null } }], state.selection, "command");
  };
}

/** Keep at least this much of a dragged object on-page so it can never be pushed
 *  fully past the page edge and lost (F2). */
export const OFF_PAGE_KEEP_PX = 24;

/** Clamp a committed anchor offset so the object keeps a grabbable sliver on-page
 *  (F2). `origin` is the anchor's reference position in page coords, `size` the
 *  object box, `page` the page box; returns the clamped offset. Pure: the host
 *  derives `origin` from the object's CURRENT laid-out rect minus its current
 *  offset (a consistent pair), so this works for any relativeFrom frame without
 *  re-running layout. Applied on the committed drop only — the live preview drags
 *  freely. */
export function clampAnchorOffsetToPage(
  origin: { x: number; y: number },
  offset: { x: number; y: number },
  size: { width: number; height: number },
  page: { width: number; height: number },
  keep = OFF_PAGE_KEEP_PX,
): { x: number; y: number } {
  const clamp = (v: number, lo: number, hi: number): number => Math.min(Math.max(v, lo), hi);
  const placedX = clamp(origin.x + offset.x, keep - size.width, page.width - keep);
  const placedY = clamp(origin.y + offset.y, keep - size.height, page.height - keep);
  return { x: placedX - origin.x, y: placedY - origin.y };
}

/** Reposition an anchored shape to absolute anchor offsets (drag-move). Pass origin
 *  "transient" for the live drag preview and "command" for the committed drop — the
 *  same revert-then-commit dance as resize keeps a drag = one undo step. The host
 *  clamps the committed offset to the page (F2, `clampAnchorOffsetToPage`) before
 *  calling this. Mirrors moveAnchoredImage. */
export function moveAnchoredShape(
  blockId: string,
  offsetXPx: number,
  offsetYPx: number,
  origin: TransactionOrigin = "command",
): Command {
  return (state) => {
    const loc = locateShape(state.doc, blockId);
    if (!loc?.block.anchor) return null; // only anchored (out-of-flow) shapes move
    const anchor: ImageAnchor = { ...loc.block.anchor, offsetXPx, offsetYPx };
    return tr([{ type: "setShapeProps", blockId, patch: { anchor } }], state.selection, origin);
  };
}

/** One member of a to-be-grouped selection: the shape's block id plus its CURRENT
 *  absolute page-coordinate top-left (px). In-flow shapes have no stored absolute
 *  position, so the host resolves these from layout (objectRect) and passes them in
 *  — keeping the command a pure function of its inputs. */
export interface GroupMemberRect {
  blockId: string;
  xPx: number;
  yPx: number;
}

/** Group 2+ top-level body shapes into a single {@link ShapeGroup} container
 *  (OOXML wpg:wgp) — the F5 authoring gesture (issue #244). The members are removed
 *  and replaced by ONE anchored (floating, in-front) group shape whose box is their
 *  union bounding box; each member becomes a child positioned in the group's child
 *  coordinate space with an IDENTITY mapping (childOffset 0, childExtent = group
 *  extent), so the round-trip group→ungroup is exact and resizing the group scales
 *  every child as one object (the group reuses the shape select/resize/anchor/z-order
 *  machinery verbatim — it *is* a shape). The caller mints `groupId` so it can select
 *  the new group after dispatch (mirrors insertTextBox). Returns null unless every
 *  member is a distinct top-level body shape and there are at least two. */
export function groupShapes(members: GroupMemberRect[], groupId: string): Command {
  return (state) => {
    if (members.length < 2) return null;
    const ids = new Set(members.map((m) => m.blockId));
    if (ids.size !== members.length) return null; // no duplicates
    const rects = members.map((m) => {
      const loc = locateShape(state.doc, m.blockId);
      if (loc?.kind !== "top" || loc.where !== "body") return null;
      return { x: m.xPx, y: m.yPx, w: loc.block.widthPx, h: loc.block.heightPx, index: loc.index, block: loc.block };
    });
    if (rects.some((r) => r === null)) return null;
    const rs = rects as NonNullable<(typeof rects)[number]>[];
    const minX = Math.min(...rs.map((r) => r.x));
    const minY = Math.min(...rs.map((r) => r.y));
    const maxX = Math.max(...rs.map((r) => r.x + r.w));
    const maxY = Math.max(...rs.map((r) => r.y + r.h));
    const gw = Math.max(1, maxX - minX);
    const gh = Math.max(1, maxY - minY);
    const children: ShapeGroupChild[] = rs.map((r) => {
      // A child's anchor/wrap/field/sdt are inert inside a group (model docs); drop
      // them so the child is a clean member drawing.
      const child: ShapeBlock = { ...r.block, revision: 0 };
      delete child.anchor;
      delete child.wrap;
      delete child.fieldId;
      delete child.sdtPath;
      return { xPx: r.x - minX, yPx: r.y - minY, shape: child };
    });
    const group: ShapeBlock = {
      kind: "shape",
      id: groupId,
      revision: 0,
      geometry: { preset: "rect" },
      group: { children, childOffsetXPx: 0, childOffsetYPx: 0, childExtentXPx: gw, childExtentYPx: gh },
      widthPx: gw,
      heightPx: gh,
      align: "left",
      anchor: { behind: false, offsetXPx: minX, offsetYPx: minY, relFromH: "page", relFromV: "page" },
    };
    // Insert the group at the lowest member index, then remove each member. removeBlock
    // resolves its target by id (index-independent), so the insert's shift is harmless
    // and the whole thing is one undo step.
    const insertIndex = Math.min(...rs.map((r) => r.index));
    const ops: Op[] = [
      { type: "insertBlock", index: insertIndex, block: group, where: "body" },
      ...members.map((m): Op => ({ type: "removeBlock", blockId: m.blockId })),
    ];
    return tr(ops, null, "command");
  };
}

/** Ungroup a {@link ShapeGroup} container back into its DIRECT children as top-level
 *  anchored shapes (issue #244) — the inverse authoring gesture. Each child is placed
 *  at its absolute page position (the group's page origin + the child's mapped local
 *  rect) and sized by the group's child→box scale, so the shapes stay exactly where
 *  they were drawn. Only one level is flattened (a nested-group child becomes a
 *  top-level group shape, matching Word). The host resolves the group's current page
 *  origin from layout and passes it in. Returns null if `blockId` isn't a top-level
 *  body group shape. */
export function ungroupShape(blockId: string, groupPageXPx: number, groupPageYPx: number): Command {
  return (state) => {
    const loc = locateShape(state.doc, blockId);
    if (loc?.kind !== "top" || loc.where !== "body" || !loc.block.group) return null;
    const g = loc.block.group;
    const sx = loc.block.widthPx / (g.childExtentXPx || 1);
    const sy = loc.block.heightPx / (g.childExtentYPx || 1);
    const insertAt = loc.index;
    const ops: Op[] = [];
    g.children.forEach((c, i) => {
      const pageX = groupPageXPx + (c.xPx - g.childOffsetXPx) * sx;
      const pageY = groupPageYPx + (c.yPx - g.childOffsetYPx) * sy;
      const child: ShapeBlock = {
        ...c.shape,
        revision: 0,
        widthPx: Math.max(1, c.shape.widthPx * sx),
        heightPx: Math.max(1, c.shape.heightPx * sy),
        anchor: { behind: false, offsetXPx: pageX, offsetYPx: pageY, relFromH: "page", relFromV: "page" },
      };
      ops.push({ type: "insertBlock", index: insertAt + i, block: child, where: "body" });
    });
    ops.push({ type: "removeBlock", blockId });
    return tr(ops, null, "command");
  };
}

/** Remove a display-equation block object — wherever it lives (body, header/footer
 *  band, or table cell) — and park the caret on a neighbour. For images use
 *  deleteImage (it also handles in-cell images). */
export function removeBlockObject(blockId: string): Command {
  return (state) => {
    // Object-selectable non-image blocks: display equations, drawing shapes, and
    // registered custom blocks. All remove identically (top-level removeBlock, or a
    // row rewrite in a cell) — only the location matters, not the block type.
    const loc =
      locateEquation(state.doc, blockId) ??
      locateShape(state.doc, blockId) ??
      locateBlock(state.doc, blockId, "custom");
    if (!loc) return null;
    if (loc.kind === "cell") {
      // In-cell equations can't go through removeBlock (it scans top-level only);
      // rewrite the row with the equation filtered out, like deleteImage.
      const table = containerBlocks(state.doc, loc.where)[loc.bi] as TableBlock;
      const row = table.rows[loc.ri]!;
      const cell = row.cells[loc.ci]!;
      const cells = row.cells.slice();
      cells[loc.ci] = { ...cell, blocks: cell.blocks.filter((b) => b.id !== blockId) };
      const caretPara = firstCellPara(cells[loc.ci]);
      return tr(
        [{ type: "setTableRow", tableId: table.id, rowIndex: loc.ri, row: { ...row, cells } }],
        caretPara ? caret(caretPara.id, 0) : state.selection,
        "command",
      );
    }
    const blocks = containerBlocks(state.doc, loc.where);
    const neighbour = blocks[loc.index + 1] ?? blocks[loc.index - 1];
    return tr([{ type: "removeBlock", blockId }], neighbour ? caret(neighbour.id, 0) : state.selection, "command");
  };
}

export function deleteImage(blockId: string): Command {
  return (state) => {
    const loc = locateImage(state.doc, blockId);
    if (!loc) return null;
    if (loc.kind === "cell") {
      const table = state.doc.blocks[loc.bi] as TableBlock;
      const row = table.rows[loc.ri]!;
      const cell = row.cells[loc.ci]!;
      const cells = row.cells.slice();
      cells[loc.ci] = { ...cell, blocks: cell.blocks.filter((b) => b.id !== blockId) };
      const caretPara = firstCellPara(cells[loc.ci]);
      return tr(
        [{ type: "setTableRow", tableId: table.id, rowIndex: loc.ri, row: { ...row, cells } }],
        caretPara ? caret(caretPara.id, 0) : state.selection,
        "command",
      );
    }
    return tr([{ type: "removeBlock", blockId }], caretAfterTable(state, loc.index, loc.where), "command");
  };
}

/** How wide a picture can be in the cell that has this paragraph. Null: it isn't in one. */
export function cellRoomPx(doc: EditorState["doc"], blockId: string): number | null {
  const loc = locateParagraph(doc, blockId);
  if (loc?.kind !== "cell") return null;
  const table = containerBlocks(doc, loc.where)[loc.bi] as TableBlock;
  const slot = buildTableGrid(table).slots[loc.ri]?.find((s) => s?.ri === loc.ri && s.ci === loc.ci);
  if (!slot) return null;
  const { pageWidthPx, marginPx } = doc.section;
  const width = table.preferredWidth?.type === "px" ? table.preferredWidth.value : pageWidthPx - marginPx.left - marginPx.right;
  const share = effectiveFractions(table).slice(slot.originCol, slot.originCol + slot.colSpan).reduce((a, b) => a + b, 0);
  const { left, right } = slot.cell.margin ?? { left: 7.2, right: 7.2 };
  return Math.max(8, width * share - left - right);
}

/** Insert an image INSIDE the caret's table cell (after the caret paragraph). */
export function insertImageInCell(src: string, widthPx: number, heightPx: number, mediaId?: string): Command {
  return (state) => {
    const sel = state.selection;
    const temporary = selectedTemporary(state);
    if (temporary) {
      const { block, start, end } = temporary;
      const taken: Op = { type: "deleteRange", blockId: block.id, start, end };
      const made = insertImageInCell(src, widthPx, heightPx, mediaId)({ ...state, doc: applyOp(state.doc, taken).doc, selection: caret(block.id, start) });
      return made && { ...made, ops: [taken, ...made.ops] };
    }
    if (!sel || !isCollapsed(sel)) return null;
    const loc = locateParagraph(state.doc, sel.focus.blockId);
    if (loc?.kind !== "cell") return null;
    const table = containerBlocks(state.doc, loc.where)[loc.bi] as TableBlock;
    const row = table.rows[loc.ri]!;
    const cell = row.cells[loc.ci]!;
    const scale = Math.min(1, cellRoomPx(state.doc, sel.focus.blockId)! / widthPx);
    const img: ImageBlock = {
      kind: "image",
      id: freshBlockId(),
      revision: 0,
      src,
      widthPx: widthPx * scale,
      heightPx: heightPx * scale,
      align: "center",
      ...insertedSpacing(cell.blocks[loc.pi] as Paragraph),
    };
    // Content address so the bytes survive serialize/export (see insertImage).
    if (mediaId) img.mediaId = mediaId;
    // At the start of the paragraph it goes in front, without an empty line. An empty paragraph
    // stays here: the row is replaced as a whole, and what others type in it would be lost.
    const blocks = cell.blocks.slice();
    blocks.splice(loc.pi + (sel.focus.offset === 0 ? 0 : 1), 0, img);
    const cells = row.cells.slice();
    cells[loc.ci] = { ...cell, blocks };
    return tr(
      [{ type: "setTableRow", tableId: table.id, rowIndex: loc.ri, row: { ...row, cells } }],
      sel,
      "command",
    );
  };
}

export function setTableColFractionsCmd(
  tableId: string,
  fractions: number[],
  origin: TransactionOrigin = "command",
): Command {
  return (state) =>
    tr([{ type: "setTableColFractions", blockId: tableId, fractions }], state.selection, origin);
}

/** Set (or clear, with `null`) a single row's fixed/min height (w:trHeight). Drives
 *  the interactive row-boundary drag — `"transient"` for live preview frames, then a
 *  final committed op — mirroring {@link setTableColFractionsCmd}. */
export function setRowHeightCmd(
  tableId: string,
  rowIndex: number,
  height: NonNullable<NonNullable<TableRow["props"]>["height"]> | null,
  origin: TransactionOrigin = "command",
): Command {
  return (state) =>
    tr([{ type: "setRowHeight", tableId, rowIndex, height }], state.selection, origin);
}

/** Set a table's column-sizing mode. When switching to "fixed" (or cancelling
 *  autofit via a column drag), pass `freezeFractions` to pin the currently-
 *  rendered widths in the SAME transaction, so one undo reverts both. */
export function setTableWidthModeCmd(
  tableId: string,
  mode: TableBlock["widthMode"],
  freezeFractions?: number[],
  origin: TransactionOrigin = "command",
): Command {
  return (state) => {
    const ops: Op[] = [];
    if (freezeFractions) ops.push({ type: "setTableColFractions", blockId: tableId, fractions: freezeFractions });
    ops.push({ type: "setTableWidthMode", blockId: tableId, mode });
    return tr(ops, state.selection, origin);
  };
}

/** Set the column-sizing mode of the table containing the caret (ribbon/menu). */
export function setTableWidthModeAtSelectionCmd(mode: TableBlock["widthMode"]): Command {
  return (state) => {
    const ctx = cellContext(state);
    if (!ctx) return null;
    const ops: Op[] = [{ type: "setTableWidthMode", blockId: ctx.table.id, mode }];
    // To the window means all of it.
    if (mode === "autofitWindow" && ctx.table.preferredWidth) ops.push({ type: "setTablePreferredWidth", blockId: ctx.table.id, width: null });
    return tr(ops, state.selection, "command");
  };
}

/** Set the preferred total width of the table containing the caret. A preferred
 *  width only applies in fixed layout, so this also switches the table to "fixed"
 *  (cancelling any AutoFit) in the SAME transaction — one undo reverts both. Pass
 *  null to clear the preference and span the full content width again. */
export function setTablePreferredWidthAtSelectionCmd(width: TableBlock["preferredWidth"] | null): Command {
  return (state) => {
    const ctx = cellContext(state);
    if (!ctx) return null;
    const ops: Op[] = [];
    if (width && ctx.table.widthMode && ctx.table.widthMode !== "fixed") {
      ops.push({ type: "setTableWidthMode", blockId: ctx.table.id, mode: "fixed" });
    }
    ops.push({ type: "setTablePreferredWidth", blockId: ctx.table.id, width });
    return tr(ops, state.selection, "command");
  };
}

/** Set the horizontal alignment of the table containing the caret (left/center/right). */
export function setTableAlignAtSelectionCmd(align: TableBlock["align"] | null): Command {
  return (state) => {
    const ctx = cellContext(state);
    if (!ctx) return null;
    return tr([{ type: "setTableAlign", blockId: ctx.table.id, align }], state.selection, "command");
  };
}

/** The table the caret/cell-selection sits in, or null. Lets the UI reflect the
 *  current table's state (e.g. tick the active AutoFit mode). */
export function tableAtSelection(state: EditorState): TableBlock | null {
  return cellContext(state)?.table ?? null;
}

// ---------------------------------------------------------------------------
// Table Properties — cell vAlign / text direction, row props, table-level props
// (issue #86). All reuse the existing setTableStructure / setRowHeight / a single
// new setTableProps op, applied over the captured selection with free undo.

/** The grid rectangle to act on: an explicit `override` / live cell-selection /
 *  straddling text selection (via cellRangeFromState), else the single cell at
 *  the caret. */
function cellRectAtSelection(
  state: EditorState,
  override?: CellSelection | null,
): { table: TableBlock; rect: GridRect } | null {
  const range = cellRangeFromState(state, override);
  if (range) return range;
  const ctx = cellContext(state);
  if (!ctx) return null;
  const grid = buildTableGrid(ctx.table);
  const origin = gridOriginOfCell(grid, ctx.ri, ctx.ci);
  if (!origin) return null;
  return { table: ctx.table, rect: { r0: origin.row, c0: origin.col, r1: origin.row, c1: origin.col } };
}

/** The inclusive table-row range covered by the selection (grid rows == table
 *  rows), or the caret's single row. */
function selectedRowRange(
  state: EditorState,
  override?: CellSelection | null,
): { table: TableBlock; r0: number; r1: number } | null {
  const found = cellRectAtSelection(state, override);
  if (!found) return null;
  const grid = buildTableGrid(found.table);
  const rect = normalizeRect(grid, found.rect);
  return { table: found.table, r0: rect.r0, r1: rect.r1 };
}

/** Set (or clear, with `null`/"top") the vertical alignment of every cell in the
 *  range — w:tcPr/w:vAlign. "top" is Word's default, so it clears the field. */
export function setCellVAlignCmd(
  vAlign: NonNullable<TableCell["vAlign"]> | null,
  range?: CellSelection | null,
): Command {
  return (state) => {
    const found = cellRectAtSelection(state, range);
    if (!found) return null;
    const grid = buildTableGrid(found.table);
    const rect = normalizeRect(grid, found.rect);
    let changed = false;
    const clear = vAlign === null || vAlign === "top";
    const rows = rebuildRows(grid, (cell, s) => {
      if (s.originRow < rect.r0 || s.originRow > rect.r1 || s.originCol < rect.c0 || s.originCol > rect.c1) return cell;
      if (clear) {
        if (cell.vAlign === undefined) return cell;
        const { vAlign: _drop, ...rest } = cell;
        changed = true;
        return rest;
      }
      if (cell.vAlign === vAlign) return cell;
      changed = true;
      return { ...cell, vAlign };
    });
    if (!changed) return null;
    return tr([structureOp(found.table, rows)], state.selection, "command");
  };
}

/** Set (or clear, with `null`/"lrTb") the text-flow direction of every cell in
 *  the range — w:tcPr/w:textDirection. "lrTb" is the default, so it clears. */
export function setCellTextDirectionCmd(
  dir: NonNullable<TableCell["textDirection"]> | null,
  range?: CellSelection | null,
): Command {
  return (state) => {
    const found = cellRectAtSelection(state, range);
    if (!found) return null;
    const grid = buildTableGrid(found.table);
    const rect = normalizeRect(grid, found.rect);
    let changed = false;
    const clear = dir === null || dir === "lrTb";
    const rows = rebuildRows(grid, (cell, s) => {
      if (s.originRow < rect.r0 || s.originRow > rect.r1 || s.originCol < rect.c0 || s.originCol > rect.c1) return cell;
      if (clear) {
        if (cell.textDirection === undefined) return cell;
        const { textDirection: _drop, ...rest } = cell;
        changed = true;
        return rest;
      }
      if (cell.textDirection === dir) return cell;
      changed = true;
      return { ...cell, textDirection: dir };
    });
    if (!changed) return null;
    return tr([structureOp(found.table, rows)], state.selection, "command");
  };
}

/** Toggle the boolean row props (w:cantSplit / w:tblHeader) on every row the
 *  selection covers. A falsy patch value clears the flag; an empty resulting
 *  `props` object is dropped. One setTableRow per row (cells are untouched, so
 *  carets survive). */
export function setRowPropsCmd(
  patch: { cantSplit?: boolean; repeatHeader?: boolean },
  range?: CellSelection | null,
): Command {
  return (state) => {
    const rr = selectedRowRange(state, range);
    if (!rr) return null;
    const ops: Op[] = [];
    rr.table.rows.forEach((row, rowIndex) => {
      if (rowIndex < rr.r0 || rowIndex > rr.r1) return;
      const props: RowProps = { ...(row.props ?? {}) };
      let rowChanged = false;
      for (const key of Object.keys(patch) as (keyof typeof patch)[]) {
        const want = patch[key] ? true : undefined;
        if (want === undefined) {
          if (props[key] !== undefined) { delete props[key]; rowChanged = true; }
        } else if (props[key] !== true) { props[key] = true; rowChanged = true; }
      }
      if (!rowChanged) return;
      const { props: _drop, ...rest } = row;
      ops.push({ type: "setTableRow", tableId: rr.table.id, rowIndex, row: Object.keys(props).length === 0 ? rest : { ...rest, props } });
    });
    if (ops.length === 0) return null;
    return tr(ops, state.selection, "command");
  };
}

/** Set (or clear, with `null`) the fixed/min height of every row the selection
 *  covers — one setRowHeight op per row in a single undoable transaction. */
export function setRowHeightAtSelectionCmd(
  height: NonNullable<RowProps["height"]> | null,
  range?: CellSelection | null,
): Command {
  return (state) => {
    const rr = selectedRowRange(state, range);
    if (!rr) return null;
    const sameHeight = (
      a: NonNullable<RowProps["height"]> | null,
      b: NonNullable<RowProps["height"]> | null,
    ): boolean => (a === b ? true : !!a && !!b && a.value === b.value && a.rule === b.rule);
    const ops: Op[] = [];
    for (let ri = rr.r0; ri <= rr.r1; ri++) {
      const cur = rr.table.rows[ri]?.props?.height ?? null;
      if (sameHeight(cur, height)) continue;
      ops.push({ type: "setRowHeight", tableId: rr.table.id, rowIndex: ri, height });
    }
    if (ops.length === 0) return null;
    return tr(ops, state.selection, "command");
  };
}

/** Resolve the table for a table-level prop edit: the caret's cell, else the
 *  live cell selection's table. */
function tableForPropsEdit(state: EditorState): TableBlock | null {
  const ctx = cellContext(state);
  if (ctx) return ctx.table;
  const cs = state.cellSelection;
  return cs ? findTableById(state.doc, cs.tableId)?.table ?? null : null;
}

/** Patch table-LEVEL props (indent + cascade defaults) of the caret/selection's
 *  table — w:tblPr/w:tblInd, w:tblBorders, w:shd, w:tblCellMar. One setTableProps
 *  op; `null` in the patch clears a field. */
export function setTablePropsAtSelectionCmd(patch: TablePropsPatch): Command {
  return (state) => {
    if (Object.keys(patch).length === 0) return null;
    const table = tableForPropsEdit(state);
    if (!table) return null;
    if (patch.defaultBorders === undefined) return tr([{ type: "setTableProps", blockId: table.id, patch }], state.selection, "command");
    // The lines of the whole table are those of its cells too, which are what is shown. A cell
    // without any says so: one that says nothing may get the grid of a table from before.
    const of = patch.defaultBorders ?? {};
    const grid = buildTableGrid(table);
    const rows = rebuildRows(grid, (cell, s) => {
      const edges = {
        top: s.originRow === 0 ? of.top : of.insideH,
        bottom: s.originRow + s.rowSpan >= grid.rows ? of.bottom : of.insideH,
        left: s.originCol === 0 ? of.left : of.insideV,
        right: s.originCol + s.colSpan >= grid.cols ? of.right : of.insideV,
      };
      return { ...cell, borders: Object.fromEntries(Object.entries(edges).filter(([, line]) => line)) };
    });
    return tr([{ type: "setTableProps", blockId: table.id, patch }, structureOp(table, rows.map(withoutContinued))], state.selection, "command");
  };
}

// ---------------------------------------------------------------------------
// Direct formatting (absolute patches — power the font/size/spacing controls)

/** Paragraphs covered by the selection, with the run-range inside each. */
function selectedSegments(state: EditorState): { block: Paragraph; start: number; end: number }[] {
  const sel = state.selection;
  if (!sel) return [];
  const [from, to] = orderedRange(state, sel);
  const blocks = paragraphsOf(state.doc);
  const fi = blockIndexOf(state.doc, from.blockId);
  const ti = blockIndexOf(state.doc, to.blockId);
  if (fi < 0 || ti < 0) return [];
  const out: { block: Paragraph; start: number; end: number }[] = [];
  for (let i = fi; i <= ti; i++) {
    const block = blocks[i]!;
    const len = textOfRuns(block.runs).length;
    out.push({
      block,
      start: i === fi ? from.offset : 0,
      end: i === ti ? to.offset : len,
    });
  }
  return out;
}

/** Absolute character-style patch over the selection (font, size, color...).
 *  Collapsed carets are handled by the wiring layer via pendingStyle. */
export function setCharStyle(patch: Partial<CharStyle>): Command {
  return (state) => {
    const sel = state.selection;
    if (!sel || isCollapsed(sel)) return null;
    const segments = selectedSegments(state).filter((s) => s.end > s.start);
    if (segments.length === 0) return null;
    const ops: Op[] = segments.map((s) => ({
      type: "setRuns",
      blockId: s.block.id,
      runs: applyStylePatchToRuns(s.block.runs, s.start, s.end, patch),
    }));
    return tr(ops, sel, "command");
  };
}

/** Reset character formatting over the selection to plain text: drop the
 *  toggleable runs of style (bold/italic/…), colour and highlight, baseline
 *  shift, letter spacing and link. Font family/size are left alone — Word's
 *  "Clear All Formatting" also reverts the paragraph to Normal, which the caller
 *  pairs with applyNamedStyle("Normal"). No-op on a collapsed caret. */
export function clearCharFormatting(): Command {
  return setCharStyle(CLEARED_FORMAT);
}
export const CLEARED_FORMAT: Partial<CharStyle> = {
  bold: false,
  italic: false,
  underline: false,
  strikethrough: false,
  color: "#202124",
  highlightColor: undefined,
  verticalAlign: undefined,
  letterSpacingPx: 0,
  link: undefined,
};

export type CaseMode = "upper" | "lower" | "sentence" | "title" | "toggle";

const applyCase = (s: string, mode: CaseMode): string => {
  switch (mode) {
    case "upper":
      return s.toUpperCase();
    case "lower":
      return s.toLowerCase();
    case "toggle":
      return [...s]
        .map((c) => (c === c.toLowerCase() ? c.toUpperCase() : c.toLowerCase()))
        .join("");
    case "title":
      return s.replace(/\p{L}[\p{L}'’]*/gu, (w) => w[0]!.toUpperCase() + w.slice(1).toLowerCase());
    case "sentence": {
      const lower = s.toLowerCase();
      // Capitalise the first letter, and the first letter after . ! ? …
      return lower.replace(/(^|[.!?…]\s+)(\p{L})/gu, (_, lead: string, ch: string) => lead + ch.toUpperCase());
    }
  }
};

/** Transform the case of the selected text, preserving every run's style. */
export function changeCaseCmd(mode: CaseMode): Command {
  return (state) => {
    const sel = state.selection;
    if (!sel || isCollapsed(sel)) return null;
    const segments = selectedSegments(state).filter((s) => s.end > s.start);
    if (segments.length === 0) return null;
    const ops: Op[] = segments.map((s) => ({
      type: "setRuns",
      blockId: s.block.id,
      runs: mapTextInRuns(s.block.runs, s.start, s.end, (t) => {
        const changed = applyCase(t, mode);
        return changed.length === t.length ? keepTokens(t, changed) : changed;
      }),
    }));
    return tr(ops, sel, "command");
  };
}

/** Shift+F3: lowercase, Then Each Word, THEN ALL, and around again. At a caret, the word. */
export function cycleCase(): Command {
  return (state) => {
    const sel = state.selection;
    if (!sel) return null;
    const at = sel.focus;
    let range: DocSelection | null = sel;
    if (isCollapsed(sel)) {
      const block = blockById(state.doc, at.blockId);
      const word = block && [...words.segment(textOfRuns(block.runs))].find((w) => w.isWordLike && at.offset >= w.index && at.offset <= w.index + w.segment.length);
      range = word ? { anchor: { blockId: at.blockId, offset: word.index }, focus: { blockId: at.blockId, offset: word.index + word.segment.length } } : null;
    }
    if (!range) return null;
    const inRange = { ...state, selection: range };
    const text = selectedSegments(inRange).map((s) => textOfRuns(s.block.runs).slice(s.start, s.end)).join(" ").replace(TOKEN, "");
    const mode: CaseMode = text === text.toLowerCase() ? "title" : text === text.toUpperCase() ? "lower" : "upper";
    const change = changeCaseCmd(mode)(inRange);
    return change && { ...change, selectionAfter: sel };
  };
}

const SIZES_PT = [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];
/** The next larger or smaller font size, as Word's buttons step. */
export function steppedFontSize(px: number, direction: 1 | -1, by: "point" | "preset"): number {
  const pt = Math.round(pxToPt(px) * 2) / 2;
  const next =
    by === "point" ? pt + direction
    : direction > 0 ? (pt < 8 ? pt + 1 : (SIZES_PT.find((s) => s > pt) ?? (Math.floor(pt / 10) + 1) * 10))
    : pt > 80 ? (Math.ceil(pt / 10) - 1) * 10
    : pt <= 8 ? pt - 1
    : SIZES_PT.filter((s) => s < pt).at(-1)!;
  return ptToPx(Math.min(1638, Math.max(1, next)));
}
/** Every size in the selection by a step, so that large text stays larger than small. */
export function stepFontSize(direction: 1 | -1, by: "point" | "preset"): Command {
  return (state) => {
    const segments = selectedSegments(state).filter((s) => s.end > s.start);
    if (segments.length === 0) return null;
    const ops: Op[] = segments.map((s) => ({
      type: "setRuns",
      blockId: s.block.id,
      runs: normalizeRuns(
        [
          ...sliceRuns(s.block.runs, 0, s.start),
          ...sliceRuns(s.block.runs, s.start, s.end).map((r) => ({ ...r, style: { ...r.style, fontSizePx: steppedFontSize(r.style.fontSizePx, direction, by) } })),
          ...sliceRuns(s.block.runs, s.end, textOfRuns(s.block.runs).length),
        ],
        s.block.runs[0]!.style,
      ),
    }));
    return tr(ops, state.selection, "command");
  };
}

/** Add (or remove, with a negative delta) left indent on every covered
 *  paragraph, clamped at zero. Mirrors Word's Increase/Decrease Indent. */
export function adjustIndentCmd(deltaPx: number): Command {
  return (state) => {
    const sel = state.selection;
    if (!sel) return null;
    const ops: Op[] = selectedSegments(state).map((s) => ({
      type: "setParaStyle",
      blockId: s.block.id,
      patch: { indentLeftPx: Math.max(0, (s.block.style.indentLeftPx ?? 0) + deltaPx) },
    }));
    return ops.length ? tr(ops, sel, "command") : null;
  };
}

/** Toggle one char-style VALUE over the selection: if every covered character
 *  already has it, clear it; otherwise set it (highlight, sub/super, ...). */
function toggleCharValue<K extends keyof CharStyle>(key: K, value: CharStyle[K]): Command {
  return (state) => {
    const sel = state.selection;
    if (!sel || isCollapsed(sel)) return null;
    const segments = selectedSegments(state).filter((s) => s.end > s.start);
    if (segments.length === 0) return null;
    const allSet = segments.every((s) =>
      sliceRuns(s.block.runs, s.start, s.end).every((r) => r.style[key] === value),
    );
    const patch = { [key]: allSet ? undefined : value } as Partial<CharStyle>;
    const ops: Op[] = segments.map((s) => ({
      type: "setRuns",
      blockId: s.block.id,
      runs: applyStylePatchToRuns(s.block.runs, s.start, s.end, patch),
    }));
    return tr(ops, sel, "command");
  };
}

export const toggleHighlight = (color = "#ffeb3b"): Command => toggleCharValue("highlightColor", color);
export const toggleVerticalAlign = (which: "sub" | "super"): Command =>
  toggleCharValue("verticalAlign", which);

/** Set (url) or remove (null) a hyperlink. A collapsed caret expands to the
 *  link it is in, or else to the word under it. */
export function setLinkCmd(url: string | null): Command {
  return (state) => {
    const sel = state.selection;
    if (!sel) return null;
    const patch: Partial<CharStyle> = { link: url ?? undefined };
    if (!isCollapsed(sel)) return setCharStyle(patch)(state);
    const block = blockById(state.doc, sel.focus.blockId);
    if (!block) return null;
    const text = textOfRuns(block.runs);
    let start = 0;
    let end = 0;
    const link = linkAtPosition(state.doc, sel.focus);
    if (link !== null) {
      let at = 0;
      for (const r of block.runs) {
        // The stretch with this link that the caret is in or at the edge of.
        if (r.style.link !== link) {
          if (end >= sel.focus.offset && end > start) break;
          start = at + r.text.length;
        }
        at += r.text.length;
        if (r.style.link === link) end = at;
      }
    } else {
      for (const s of words.segment(text)) {
        const sEnd = s.index + s.segment.length;
        if (s.isWordLike && sel.focus.offset >= s.index && sel.focus.offset <= sEnd) {
          start = s.index;
          end = sEnd;
          break;
        }
      }
    }
    if (end <= start) return null;
    return tr(
      [{ type: "setRuns", blockId: block.id, runs: applyStylePatchToRuns(block.runs, start, end, patch) }],
      sel,
      "command",
    );
  };
}

/** Put linked text at the caret, or in place of the selection. */
export function insertLink(text: string, url: string): Command {
  return (state) => insertText(text, "command")({ ...state, pendingStyle: { ...state.pendingStyle, link: url } });
}

/** Paragraph-property patch (line spacing, indents...) over covered paragraphs. */
export function setParaProps(patch: Partial<ParaStyle>): Command {
  return (state) => {
    const sel = state.selection;
    if (!sel) return null;
    const ops: Op[] = selectedSegments(state).map((s) => ({
      type: "setParaStyle",
      blockId: s.block.id,
      patch,
    }));
    return ops.length ? tr(ops, sel, "command") : null;
  };
}

// ---------------------------------------------------------------------------
// Named styles (Word's style gallery) — apply / update-to-match / create

import {
  defaultStylesheet,
  descendantsOf,
  mergeDuplicateNamedStyles,
  paragraphsWithStyle,
  resolveCharStyle,
  resolveStyle,
  styleById,
  styleType,
  wouldCycle,
  type NamedStyle,
  type NamedStyleType,
  type Stylesheet,
} from "@cw/shared";

/** A style definition the UI hands to upsertNamedStyle. `id` present ⇒ update in
 *  place; absent ⇒ create (id derived from the name). */
export interface NamedStyleSpec {
  id?: string;
  name: string;
  type: NamedStyleType;
  basedOn?: string;
  char?: Partial<CharStyle>;
  para?: Partial<ParaStyle>;
}

/** Every paragraph holding a run that references character style `id`. */
export const sheetOf = (state: EditorState): Stylesheet => state.doc.stylesheet ?? defaultStylesheet();

/** Restyle one paragraph to a style's RESOLVED templates: para props the style
 *  defines are set (plus the namedStyle ref); char fields the style defines are
 *  patched onto every run — direct formatting on other fields survives (Word). */
function restyleOps(block: Paragraph, char: Partial<CharStyle>, para: Partial<ParaStyle>, styleId?: string, sheet?: Stylesheet): Op[] {
  const ops: Op[] = [];
  const paraPatch: Partial<ParaStyle> = { ...para };
  // The number of a numbered heading goes with its style.
  const before = sheet && block.style.namedStyle !== undefined ? resolveStyle(sheet, block.style.namedStyle).para : undefined;
  if (before?.list && !para.list && block.style.list?.listId === before.list.listId) paraPatch.list = undefined;
  // And so does the new page that it begins.
  if (before?.pageBreakBefore && para.pageBreakBefore === undefined && block.style.pageBreakBefore) paraPatch.pageBreakBefore = false;
  if (styleId !== undefined) paraPatch.namedStyle = styleId;
  ops.push({ type: "setParaStyle", blockId: block.id, patch: paraPatch });
  if (Object.keys(char).length > 0) {
    const len = textOfRuns(block.runs).length;
    const runs =
      len === 0
        ? [{ text: "", style: { ...(block.runs[0]?.style ?? DEFAULT_CELL_CHAR), ...char } }]
        : applyStylePatchToRuns(block.runs, 0, len, char);
    ops.push({ type: "setRuns", blockId: block.id, runs });
  }
  return ops;
}

export function applyNamedStyle(styleId: string, origin: TransactionOrigin = "command"): Command {
  return (state) => {
    const sel = state.selection;
    if (!sel) return null;
    const sheet = sheetOf(state);
    if (!styleById(sheet, styleId)) return null;
    const { char, para } = resolveStyle(sheet, styleId);
    const ops: Op[] = [];
    const seen = new Set<string>();
    for (const s of selectedSegments(state)) {
      if (seen.has(s.block.id)) continue;
      seen.add(s.block.id);
      ops.push(...restyleOps(s.block, char, para, styleId, sheet));
    }
    return ops.length ? tr(ops, sel, origin) : null;
  };
}

/** What a heading level looks like that the document has no style for yet. */
const HEADING_SIZES_PX = [24, 19, 17, 16, 15, 14];
/** Make the paragraphs a heading of this level (1 to 6), adding the style if it is missing. */
export function applyHeading(level: number): Command {
  return (state) => {
    const sheet = sheetOf(state);
    const style = headingStyle(sheet, level);
    if (sheet.styles.includes(style)) return applyNamedStyle(style.id)(state);
    const { id: _new, ...spec } = style;
    return upsertNamedStyle({ ...spec, type: "paragraph" })(state);
  };
}

/** The document's style for a heading level, or a new one that isn't in the sheet yet. */
export function headingStyle(sheet: Stylesheet, level: number): NamedStyle {
  const id = `Heading${level}`;
  // A file from another language's Word may call the style "berschrift3".
  const own = sheet.styles.find((s) => styleType(s) === "paragraph" && (s.id === id || s.name.toLowerCase() === `heading ${level}`));
  if (own) return own;
  const above = sheet.styles.find((s) => s.id === `Heading${level - 1}`) ?? sheet.styles.find((s) => s.id === "Heading1");
  return {
    id,
    name: `Heading ${level}`,
    type: "paragraph",
    basedOn: above?.id ?? sheet.defaultStyleId,
    char: { fontSizePx: HEADING_SIZES_PX[level - 1]!, bold: true },
    para: { spaceBeforePx: 12, spaceAfterPx: 4, keepWithNext: true },
  };
}

/** Apply a CHARACTER style to the selected run range only (not the paragraph):
 *  bake the style's resolved char props over the runs and tag them with its id
 *  (w:rStyle). No-op on a collapsed caret or a non-character style. */
export function applyCharStyle(styleId: string, origin: TransactionOrigin = "command"): Command {
  return (state) => {
    const sel = state.selection;
    if (!sel || isCollapsed(sel)) return null;
    const sheet = sheetOf(state);
    const st = styleById(sheet, styleId);
    if (!st || styleType(st) !== "character") return null;
    const patch: Partial<CharStyle> = { ...resolveCharStyle(sheet, styleId), charStyleId: styleId };
    const segments = selectedSegments(state).filter((s) => s.end > s.start);
    if (segments.length === 0) return null;
    const ops: Op[] = segments.map((s) => ({
      type: "setRuns",
      blockId: s.block.id,
      runs: applyStylePatchToRuns(s.block.runs, s.start, s.end, patch),
    }));
    return tr(ops, sel, origin);
  };
}

/** A captured paragraph (id + full para style + runs) — the unit a hover style
 *  preview snapshots before applying transiently, then restores on mouse-out. */
export interface ParaSnapshot {
  id: string;
  style: ParaStyle;
  runs: Run[];
}

/** Restore captured paragraphs to their exact pre-preview state. Used to revert a
 *  non-destructive style hover-preview (dispatched with the "transient" origin so
 *  it never touches the undo stack). Clears any para key the preview added by first
 *  unsetting every current key, then re-applying the snapshot's style; `setRuns`
 *  fully replaces the runs, so the restore is exact. */
export function restoreParagraphsCmd(snaps: ParaSnapshot[], origin: TransactionOrigin = "transient"): Command {
  return (state) => {
    const ops: Op[] = [];
    for (const snap of snaps) {
      const cur = blockById(state.doc, snap.id);
      if (!cur || cur.kind !== "paragraph") continue;
      const patch: Partial<ParaStyle> = {};
      for (const key of Object.keys(cur.style) as (keyof ParaStyle)[]) (patch as Record<string, unknown>)[key] = undefined;
      Object.assign(patch, snap.style);
      ops.push({ type: "setParaStyle", blockId: snap.id, patch });
      ops.push({ type: "setRuns", blockId: snap.id, runs: snap.runs });
    }
    return ops.length ? tr(ops, state.selection, origin) : null;
  };
}

/** Every range referencing a named style, for "select all instances" + counts.
 *  Paragraph styles → each whole paragraph; character styles → each contiguous
 *  run range carrying the style's id. Empty when the style is unknown/unused. */
export function styleInstanceRanges(doc: EditorState["doc"], styleId: string): { blockId: string; start: number; end: number }[] {
  const sheet = doc.stylesheet ?? defaultStylesheet();
  const st = styleById(sheet, styleId);
  if (!st) return [];
  const out: { blockId: string; start: number; end: number }[] = [];
  if (styleType(st) === "character") {
    for (const p of paragraphsOf(doc)) {
      let offset = 0;
      let runStart: number | null = null;
      for (const r of p.runs) {
        const match = r.style.charStyleId === styleId;
        if (match && runStart === null) runStart = offset;
        if (!match && runStart !== null) { out.push({ blockId: p.id, start: runStart, end: offset }); runStart = null; }
        offset += r.text.length;
      }
      if (runStart !== null) out.push({ blockId: p.id, start: runStart, end: offset });
    }
  } else {
    for (const p of paragraphsWithStyle(doc, styleId)) out.push({ blockId: p.id, start: 0, end: textOfRuns(p.runs).length });
  }
  return out;
}

// Char keys that count as "direct formatting" — a run value here that differs from
// its resolved named/char style is a local override (drives the panel's chip).
const DIRECT_FORMAT_KEYS: (keyof CharStyle)[] = [
  "bold", "italic", "underline", "underlineStyle", "strikethrough", "doubleStrikethrough",
  "color", "fontFamily", "fontSizePx", "highlightColor", "verticalAlign", "smallCaps", "caps",
];

/** Does the caret/position carry direct character formatting overriding its named
 *  (+ character) style? Compares the run's concrete style against the style baked
 *  from the stylesheet. Drives the "direct formatting" override chip. */
export function hasDirectFormattingAt(doc: EditorState["doc"], pos: DocPosition): boolean {
  const block = blockById(doc, pos.blockId);
  if (!block || block.kind !== "paragraph") return false;
  const runStyle = typingStyleAt(block.runs, pos.offset);
  if (!runStyle) return false;
  const sheet = doc.stylesheet ?? defaultStylesheet();
  const styleId = block.style.namedStyle ?? sheet.defaultStyleId;
  const charStyleId = runStyle.charStyleId;
  const base: CharStyle = {
    ...DEFAULT_CHAR_STYLE,
    ...resolveStyle(sheet, styleId).char,
    ...(charStyleId ? resolveCharStyle(sheet, charStyleId) : {}),
  };
  const cur: CharStyle = { ...DEFAULT_CHAR_STYLE, ...runStyle };
  return DIRECT_FORMAT_KEYS.some((k) => cur[k] !== base[k]);
}

/** Re-patch only the runs of `block` that reference character style `styleId`,
 *  merging the resolved `char` over them (leaving the paragraph and other runs
 *  untouched). The charStyleId marker is preserved. */
/** Numbers are rounded in more than one way on reading. */
const sameValue = (a: unknown, b: unknown): boolean => a === b || (typeof a === "number" && typeof b === "number" && Math.abs(a - b) < 0.01) || (typeof a === "object" && a !== null && typeof b === "object" && b !== null && JSON.stringify(a) === JSON.stringify(b));

type Look = Record<string, unknown>;

/** What text has where no style says anything: the defaults of its Word file, or else those of Word. */
function unsaidLook(doc: EditorState["doc"], sheet: Stylesheet): { char: Look; para: Look } {
  const xml = sheet.carried?.["w:docDefaults"] ?? "";
  const said = (tag: string): Record<string, string> => Object.fromEntries([...(new RegExp(`<${tag}( [^>]*)>`).exec(xml)?.[1] ?? "").matchAll(/ w:(\w+)="([^"]*)"/g)].map((m) => [m[1]!, m[2]!]));
  const px = (value: string | undefined, each: number): number | undefined => (value !== undefined && Number.isFinite(Number(value)) ? Math.round(Number(value) * each * 100) / 100 : undefined);
  const on = (tag: string): boolean => new RegExp(`<${tag}(?: w:val="(?:1|true|on)")?/>`).test(xml);
  const [fonts, spacing, indent, line] = [said("w:rFonts"), said("w:spacing"), said("w:ind"), said("w:u")];
  const underline = (line["val"] ?? "none") !== "none";
  const slot = /^(major|minor)/.exec(fonts["asciiTheme"] ?? "")?.[1];
  const theme = slot && doc.parts?.find((part) => /(^|\/)theme\d*\.xml$/.test(part.path))?.text;
  const ofTheme = theme ? new RegExp(`<a:${slot}Font>\\s*<a:latin [^>]*?typeface="([^"]+)"`).exec(theme)?.[1] : undefined;
  const [font, color, kern] = [slot ? ofTheme : (fonts["ascii"] ?? fonts["hAnsi"] ?? "Times New Roman"), said("w:color")["val"], px(said("w:kern")["val"], 2 / 3)];
  const fixed = spacing["lineRule"] === "exact" || spacing["lineRule"] === "atLeast" ? spacing["lineRule"] : undefined;
  return {
    char: {
      fontFamily: font === undefined ? undefined : `${font}, serif`, fontSizePx: px(said("w:sz")["val"], 2 / 3) ?? 16, color: color && color !== "auto" ? `#${color.toLowerCase()}` : "#000000",
      bold: on("w:b"), italic: on("w:i"), underline, underlineStyle: underline ? UNDERLINE_STYLE_MAP[line["val"]!] : undefined,
      underlineColor: underline && line["color"] && line["color"] !== "auto" ? `#${line["color"].toLowerCase()}` : undefined, strikethrough: on("w:strike"), ...(kern === undefined ? {} : { kerningMinPx: kern }),
    },
    para: {
      align: JC_MAP[said("w:jc")["val"] ?? "left"] ?? "left", indentLeftPx: px(indent["left"] ?? indent["start"], 1 / 15) ?? 0,
      indentFirstLinePx: px(indent["firstLine"], 1 / 15) ?? px(indent["hanging"], -1 / 15) ?? 0, spaceBeforePx: px(spacing["before"], 1 / 15) ?? 0, spaceAfterPx: px(spacing["after"], 1 / 15) ?? 0,
      lineHeight: fixed ? 1 : Math.round((Number(spacing["line"]) || 240) * (1e4 / 240)) / 1e4, ...(fixed ? { lineRule: fixed, lineHeightPx: px(spacing["line"], 1 / 15) } : {}),
    },
  };
}

/** What text is, and not how it looks: no style has it. */
const NOT_LOOK = new Set([
  "link", "footnoteRef", "endnoteRef", "noteMark", "sdtPath", "fieldId", "charStyleId", "equation", "fitTextPx", "rtl",
  "namedStyle", "sectionBreak", "columnBreakBefore", "tocEntry", "pageBreakOnly", "markShown",
]);
const lookOnly = <T extends object>(style: T, but: readonly string[] = []): Partial<T> =>
  Object.fromEntries(Object.entries(style).filter(([k]) => !NOT_LOOK.has(k) && !but.includes(k))) as Partial<T>;

/** One property of Word in several of ours. */
const TOGETHER = [
  ["lineHeight", "lineRule", "lineHeightPx"], ["shading", "shadingCleared"], ["borders", "bordersCleared"], ["highlightColor", "highlightCleared"],
  ["underline", "underlineStyle", "underlineColor"], ["spaceBeforePx", "spaceBeforeAuto"], ["spaceAfterPx", "spaceAfterAuto"], ["list", "listCleared"],
];
const togetherWith = (key: string): readonly string[] => TOGETHER.find((g) => g.includes(key)) ?? [key];

/** What a style and those it is based on say. The nearest that says anything of what goes together says all of it. */
function saidBy(sheet: Stylesheet, id: string, of: "char" | "para"): Look {
  const chain: Look[] = [];
  const seen = new Set<string>();
  for (let style = styleById(sheet, id); style && !seen.has(style.id); style = style.basedOn === undefined ? undefined : styleById(sheet, style.basedOn)) {
    seen.add(style.id);
    chain.unshift(style[of] as Look);
  }
  const look: Look = {};
  for (const said of chain) {
    const keys = Object.keys(said).filter((k) => said[k] !== undefined);
    for (const key of keys.flatMap(togetherWith)) delete look[key];
    for (const key of keys) look[key] = said[key];
  }
  return look;
}

/** What a changed style changes in text that has the look `now`: only what the style says otherwise than before. In text of
 *  the style itself that is set everywhere; in text of the styles based on it, what was formatted by hand stays. */
function followed(now: Look, before: Look, after: Look, unsaid: Look, own: boolean, except: Look = {}): Look | null {
  const patch: Look = {};
  const done = new Set<string>();
  for (const key of [...Object.keys(before), ...Object.keys(after)]) {
    if (done.has(key)) continue;
    const keys = togetherWith(key);
    for (const k of keys) done.add(k);
    if (NOT_LOOK.has(key) || keys.some((k) => except[k] !== undefined)) continue;
    // What we only carry belongs to the style that says it.
    if (!own && key === "carried") continue;
    const look = (said: Look): unknown[] => (keys.some((k) => said[k] !== undefined) ? keys.map((k) => said[k] ?? (k in DEFAULT_CHAR_STYLE || k in DEFAULT_PARA_STYLE ? unsaid[k] : undefined)) : keys.map((k) => unsaid[k]));
    const [was, is] = [look(before), look(after)];
    const same = (to: unknown[]): boolean => keys.every((k, i) => sameValue(now[k], to[i]) || (k === "lineHeight" && to[1] !== undefined)); // which counts with no fixed height
    if (sameValue(was, is) || same(is)) continue;
    // Without the theme it isn't known which font it has.
    if ((own || same(was)) && !(key === "fontFamily" && is[0] === undefined)) keys.forEach((k, i) => { patch[k] = is[i]; });
  }
  return Object.keys(patch).length > 0 ? patch : null;
}

const withLook = (run: Paragraph["runs"][number], patch: Look | null): Paragraph["runs"][number] =>
  patch ? { ...run, style: Object.fromEntries(Object.entries({ ...run.style, ...patch }).filter(([, v]) => v !== undefined)) as unknown as CharStyle } : run;

/** Everything that follows when a style changes: its own text and that of all styles based on it. */
function followOps(doc: EditorState["doc"], before: Stylesheet, after: Stylesheet, id: string): Op[] {
  const ops: Op[] = [];
  const changed = new Set([id, ...descendantsOf(after, id)]);
  const unsaid = unsaidLook(doc, before);
  const looks = new Map<string, Record<"before" | "after", Record<"char" | "para", Look>>>();
  const lookOf = (style: string) => {
    let look = looks.get(style);
    if (!look) {
      const of = (sheet: Stylesheet) => ({ char: saidBy(sheet, style, "char"), para: saidBy(sheet, style, "para") });
      looks.set(style, (look = { before: of(before), after: of(after) }));
    }
    return look;
  };
  for (const p of paragraphsOf(doc)) {
    const named = p.style.namedStyle ?? after.defaultStyleId;
    const own = p.style.namedStyle === id;
    const look = changed.has(named) ? lookOf(named) : undefined;
    if (look) {
      const patch = followed(p.style as unknown as Look, look.before.para, look.after.para, unsaid.para, own);
      if (patch) ops.push({ type: "setParaStyle", blockId: p.id, patch });
    }
    let touched = false;
    const runs = (p.runs.length > 0 ? p.runs : [{ text: "", style: DEFAULT_CELL_CHAR }]).map((run) => {
      const ofText = run.style.charStyleId !== undefined && styleById(after, run.style.charStyleId) ? run.style.charStyleId : undefined;
      const now = run.style as unknown as Look;
      let next = run;
      if (look) next = withLook(next, followed(now, look.before.char, look.after.char, unsaid.char, own, ofText ? lookOf(ofText).after.char : undefined));
      if (ofText && changed.has(ofText)) {
        // Where the character style is silent, its text has the look of the paragraph.
        const under: Look = { ...unsaid.char, ...(look ?? lookOf(named)).after.char };
        next = withLook(next, followed(now, lookOf(ofText).before.char, lookOf(ofText).after.char, under, ofText === id));
      }
      touched ||= next !== run;
      return next;
    });
    if (touched) ops.push({ type: "setRuns", blockId: p.id, runs });
  }
  return ops;
}

/** Create-or-update a named style from a spec, then RE-BAKE every piece of content
 *  referencing it so the visible formatting tracks the (re)definition — paragraphs
 *  for paragraph styles, runs for character styles. The whole thing is one undoable
 *  transaction (setStylesheet + the re-patch ops). The single generalized creator;
 *  createStyleFromSelection / updateStyleToSelection are thin wrappers over it. */
export function upsertNamedStyle(spec: NamedStyleSpec): Command {
  return (state) => {
    const sel = state.selection;
    const name = spec.name.trim();
    if (name.length === 0) return null;
    const sheet = sheetOf(state);
    const isCharacter = spec.type === "character";
    const existing = spec.id ? styleById(sheet, spec.id) : undefined;
    const id = spec.id ?? name.replace(/\s+/g, "");
    if (!existing && styleById(sheet, id)) return null; // creating but id taken
    if (wouldCycle(sheet, id, spec.basedOn)) return null;

    const style: NamedStyle = {
      id,
      name,
      type: spec.type,
      char: { ...(spec.char ?? {}) },
      para: isCharacter ? {} : { ...(spec.para ?? {}) },
    };
    if (spec.basedOn) style.basedOn = spec.basedOn;

    const styles = existing
      ? sheet.styles.map((s) => (s.id === id ? style : s))
      : [...sheet.styles, style];
    const stylesheet: Stylesheet = { ...sheet, styles };

    const ops: Op[] = [{ type: "setStylesheet", stylesheet }];
    if (existing) ops.push(...followOps(state.doc, sheet, stylesheet, id));
    else if (!isCharacter) {
      const { char, para } = resolveStyle(stylesheet, id);
      const seen = new Set<string>();
      // A brand-new paragraph style applies to the current selection (like
      // Word's "New style from selection").
      if (sel) {
        for (const s of selectedSegments(state)) {
          if (seen.has(s.block.id)) continue;
          seen.add(s.block.id);
          ops.push(...restyleOps(s.block, char, para, id));
        }
      }
    }
    return tr(ops, sel, "command");
  };
}

/** What a style can take over from a paragraph: how it looks, not that a page or section was broken there. */
function lookFor(block: Paragraph, before?: Partial<ParaStyle>, ofAll = false): Partial<ParaStyle> {
  const para = lookOnly(block.style, ["carried"]);
  for (const key of OF_ITS_PLACE) delete para[key];
  // Every heading is based on the default style, and would be an item of the list.
  if (ofAll && !before?.list) delete para.list;
  return before?.pageBreakBefore === undefined ? para : { ...para, pageBreakBefore: block.style.pageBreakBefore === true };
}

/** Word's "Update <style> to Match Selection": redefine the style from the caret
 *  formatting (self-contained — drops basedOn), then re-bake referencing content. */
export function updateStyleToSelection(styleId: string): Command {
  return (state) => {
    const sel = state.selection;
    if (!sel) return null;
    const sheet = sheetOf(state);
    const existing = styleById(sheet, styleId);
    if (!existing) return null;
    const block = blockById(state.doc, sel.focus.blockId);
    if (!block) return null;
    const typed = typingStyleAt(block.runs, sel.focus.offset);
    if (!typed) return null;
    const char = lookOnly(typed);
    if (styleType(existing) === "character") {
      return upsertNamedStyle({ id: styleId, name: existing.name, type: "character", char })(state);
    }
    return upsertNamedStyle({ id: styleId, name: existing.name, type: "paragraph", char, para: lookFor(block, resolveStyle(sheet, styleId).para, styleId === sheet.defaultStyleId) })(state);
  };
}

/** Create a new paragraph style from the caret's formatting and apply it. */
export function createStyleFromSelection(name: string): Command {
  return (state) => {
    const sel = state.selection;
    if (!sel || name.trim().length === 0) return null;
    const block = blockById(state.doc, sel.focus.blockId);
    if (!block) return null;
    const typed = typingStyleAt(block.runs, sel.focus.offset);
    if (!typed) return null;
    const char = lookOnly(typed);
    return upsertNamedStyle({ name, type: "paragraph", char, para: lookFor(block) })(state);
  };
}

/** Rename a style's display name only. The id is the docx key referenced by
 *  content, so it never changes — no re-patch needed. */
export function renameNamedStyle(styleId: string, newName: string): Command {
  return (state) => {
    const sel = state.selection;
    const sheet = sheetOf(state);
    const existing = styleById(sheet, styleId);
    if (!existing || newName.trim().length === 0) return null;
    const stylesheet: Stylesheet = {
      ...sheet,
      styles: sheet.styles.map((s) => (s.id === styleId ? { ...s, name: newName.trim() } : s)),
    };
    return tr([{ type: "setStylesheet", stylesheet }], sel, "command");
  };
}

/** Make `styleId` the document's default (Word's w:default="1"). */
export function setDefaultStyle(styleId: string): Command {
  return (state) => {
    const sel = state.selection;
    const sheet = sheetOf(state);
    if (!styleById(sheet, styleId)) return null;
    if (sheet.defaultStyleId === styleId) return null;
    return tr([{ type: "setStylesheet", stylesheet: { ...sheet, defaultStyleId: styleId } }], sel, "command");
  };
}

/** Delete a named style. Content referencing it falls back to the style's
 *  basedOn (if a still-present style of the same type) else the default style,
 *  and is RE-PATCHED so its visible formatting matches the new reference.
 *  basedOn chains pointing at the deleted style are rewritten to its parent.
 *  The default style cannot be deleted. */
export function deleteNamedStyle(styleId: string): Command {
  return (state) => {
    const sel = state.selection;
    const sheet = sheetOf(state);
    const victim = styleById(sheet, styleId);
    if (!victim || sheet.defaultStyleId === styleId) return null;

    const parent = victim.basedOn ? styleById(sheet, victim.basedOn) : undefined;
    // Same-type fallback keeps semantics (a paragraph keeps a paragraph style).
    const fallbackId =
      parent && styleType(parent) === styleType(victim) ? parent.id : sheet.defaultStyleId;

    const styles = sheet.styles
      .filter((s) => s.id !== styleId)
      // Reparent any child that based on the victim onto the victim's parent.
      .map((s) => {
        if (s.basedOn !== styleId) return s;
        const { basedOn: _drop, ...rest } = s;
        return victim.basedOn !== undefined ? { ...rest, basedOn: victim.basedOn } : rest;
      });
    const stylesheet: Stylesheet = { ...sheet, styles };

    const ops: Op[] = [{ type: "setStylesheet", stylesheet }];
    if (styleType(victim) === "character") {
      // Strip the reference from runs that carried it (formatting stays baked).
      for (const block of paragraphsOf(state.doc)) {
        if (!block.runs.some((r) => r.style.charStyleId === styleId)) continue;
        const runs = block.runs.map((r) =>
          r.style.charStyleId === styleId ? { ...r, style: { ...r.style, charStyleId: undefined } } : r,
        );
        ops.push({ type: "setRuns", blockId: block.id, runs });
      }
    } else {
      const { char, para } = resolveStyle(stylesheet, fallbackId);
      for (const p of paragraphsWithStyle(state.doc, styleId)) {
        ops.push(...restyleOps(p, char, para, fallbackId));
      }
    }
    return tr(ops, sel, "command");
  };
}

/** Collapse named styles that are identical except for their name (e.g. importer
 *  duplicates), remapping content references to the surviving style. Since merged
 *  styles share identical formatting, only the references move — no re-bake needed.
 *  No-op (returns null) when there are no duplicates. One undoable transaction. */
export function mergeDuplicateStyles(): Command {
  return (state) => {
    const sel = state.selection;
    const sheet = sheetOf(state);
    const { sheet: merged, remap } = mergeDuplicateNamedStyles(sheet);
    if (remap.size === 0) return null;
    const ops: Op[] = [{ type: "setStylesheet", stylesheet: merged }];
    for (const p of paragraphsOf(state.doc)) {
      const ns = p.style.namedStyle;
      if (ns !== undefined && remap.has(ns)) {
        ops.push({ type: "setParaStyle", blockId: p.id, patch: { namedStyle: remap.get(ns)! } });
      }
      if (p.runs.some((r) => r.style.charStyleId !== undefined && remap.has(r.style.charStyleId))) {
        const runs = p.runs.map((r) =>
          r.style.charStyleId !== undefined && remap.has(r.style.charStyleId)
            ? { ...r, style: { ...r.style, charStyleId: remap.get(r.style.charStyleId)! } }
            : r,
        );
        ops.push({ type: "setRuns", blockId: p.id, runs });
      }
    }
    return tr(ops, sel, "command");
  };
}

export function setAlignment(align: ParaStyle["align"]): Command {
  return (state) => {
    const sel = state.selection;
    if (!sel) return null;
    const [from, to] = orderedRange(state, sel);
    const fi = blockIndexOf(state.doc, from.blockId);
    const ti = blockIndexOf(state.doc, to.blockId);
    const blocks = paragraphsOf(state.doc);
    const ops: Op[] = [];
    for (let i = fi; i <= ti; i++) {
      ops.push({ type: "setParaStyle", blockId: blocks[i]!.id, patch: { align } });
    }
    return tr(ops, sel, "command");
  };
}

/** Set the base writing direction (LTR/RTL, OOXML w:bidi) on the selected
 *  paragraphs. RTL right-aligns by default and lays text out right-to-left. */
export function setDirection(direction: "ltr" | "rtl"): Command {
  return (state) => {
    const sel = state.selection;
    if (!sel) return null;
    const [from, to] = orderedRange(state, sel);
    const fi = blockIndexOf(state.doc, from.blockId);
    const ti = blockIndexOf(state.doc, to.blockId);
    const blocks = paragraphsOf(state.doc);
    const ops: Op[] = [];
    for (let i = fi; i <= ti; i++) {
      ops.push({ type: "setParaStyle", blockId: blocks[i]!.id, patch: { direction } });
    }
    return tr(ops, sel, "command");
  };
}

// ---------------------------------------------------------------------------
// Page groups (visual "Organize Pages" reorder). A page group is a contiguous
// range of body blocks delimited by a hard break (page break / section break);
// see ../layout/pageGroups. These wrap the pure ops into undoable transactions.

/** Move the movable unit [firstId…lastId] so it lands immediately before
 *  `anchorId` (or the document end when null). No-op transaction for an in-place
 *  or invalid move. */
export function reorderPageGroupCmd(firstId: string, lastId: string, anchorId: string | null): Command {
  return (state) => {
    const ops = reorderPageGroupsOps(state.doc, firstId, lastId, anchorId);
    return ops.length ? tr(ops, state.selection, "command") : null;
  };
}

/** Delete the movable unit [firstId…lastId] (its whole block range). No-op when
 *  that would empty the document. Clears the selection since it may have pointed
 *  into the removed blocks. */
export function deletePageGroupCmd(firstId: string, lastId: string): Command {
  return (state) => {
    const ops = deletePageGroupOps(state.doc, firstId, lastId);
    return ops.length ? tr(ops, null, "command") : null;
  };
}

/** Pin a page break before a paragraph — the "Organize Pages" repair pass uses
 *  this on a group that merged onto the previous page after a reorder. No-op if
 *  the block isn't a paragraph or already breaks. */
export function pinPageBreakBeforeCmd(blockId: string): Command {
  return (state) => {
    const ops = pinPageBreakBeforeOps(state.doc, blockId);
    return ops.length ? tr(ops, state.selection, "command") : null;
  };
}
