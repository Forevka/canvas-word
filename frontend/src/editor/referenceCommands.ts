// Captions, lists of captions, cross-references and numbered headings. What their numbers
// are is worked out in shared/references.ts; these commands only put the pieces in the
// document, with the text that they have at that moment.

import type { Block, CharStyle, FieldDef, FieldSpec, HeadingNumbering, NamedStyle, Paragraph, ParaStyle, ReferenceTarget, Run, Stylesheet, TableBlock } from "@cw/shared";
import type { BookmarkRange, Op } from "@cw/shared";
import {
  DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, CAPTION_STYLE_ID, HEADING_LIST_ID,
  applyOps, bodyParagraphs, buildCaptionList, buildInstruction, buildTocInstruction, captionAt, captionNumberSpec,
  freshId, freshReferenceName, headingListDefinition, headingStyles, isCaptionStyle, isHiddenBookmark, locateBlock, locateParagraph,
  resolveReferences, resolveStyle, sequenceName, textOfRuns,
} from "@cw/shared";
import { caret, fieldBaseStyle, sheetOf, tr, withSelectionDeleted } from "./commands";
import type { Command, EditorState } from "./state";

type Doc = EditorState["doc"];

const OBJECT_KINDS = ["image", "shape", "equation", "table"] as const;
type CaptionedKind = (typeof OBJECT_KINDS)[number];
const isObject = (b: Block | undefined): b is Extract<Block, { kind: CaptionedKind }> =>
  b !== undefined && (OBJECT_KINDS as readonly string[]).includes(b.kind);

/** A run that shows a field. */
const fieldRun = (id: string, style: CharStyle, text: string | undefined): Run => ({ text: text ?? "1", style: { ...style, fieldId: id } });
const setField = (id: string, spec: FieldSpec): Op => {
  const def: FieldDef = { id, instruction: buildInstruction(spec), name: spec.type, kind: "builtin", spec };
  return { type: "setField", id, def };
};

/** The ops of `build`, with the fields showing what they will show once it is done. */
function withFieldTexts(doc: Doc, build: (shown: ReadonlyMap<string, string>) => Op[]): Op[] {
  return build(resolveReferences(applyOps(doc, build(new Map()))).shown);
}

// ---------------------------------------------------------------------------
// Captions

/** Where a caption goes: beside an object, or after the caret's paragraph. */
interface CaptionPlace {
  object: Extract<Block, { kind: CaptionedKind }> | null;
  /** Its index among its siblings. */
  index: number;
  /** The cell it is in, if it is in one. */
  cell?: { table: TableBlock; row: number; cell: number };
}

/** What a caption would be about: the selected object; the picture the caret is right
 *  after; the table it is in. */
function captionPlace(state: EditorState, objectId?: string | null): CaptionPlace | null {
  const { doc } = state;
  if (objectId) {
    for (const kind of OBJECT_KINDS) {
      const loc = locateBlock(doc, objectId, kind);
      if (!loc) continue;
      if (loc.where !== "body") return null;
      if (loc.kind === "top") return { object: loc.block, index: loc.index };
      return { object: loc.block, index: loc.ii, cell: { table: doc.blocks[loc.bi] as TableBlock, row: loc.ri, cell: loc.ci } };
    }
    return null;
  }
  const focus = state.selection?.focus;
  const loc = focus && locateParagraph(doc, focus.blockId);
  if (!loc || (loc.kind !== "top" && loc.kind !== "cell") || (loc.kind === "cell" && loc.where !== "body")) return null;
  if (loc.kind === "cell") {
    const table = doc.blocks[loc.bi] as TableBlock;
    const blocks = table.rows[loc.ri]!.cells[loc.ci]!.blocks;
    const index = blocks.findIndex((b) => b.id === focus.blockId);
    const before = blocks[index - 1];
    if (isObject(before) && before.kind !== "table") return { object: before, index: index - 1, cell: { table, row: loc.ri, cell: loc.ci } };
    return { object: table, index: loc.bi };
  }
  const before = doc.blocks[loc.bi - 1];
  const p = doc.blocks[loc.bi] as Paragraph;
  if (isObject(before) && (focus.offset === 0 || textOfRuns(p.runs) === "")) return { object: before, index: loc.bi - 1 };
  // Not between the entries of a list, but after it.
  let index = loc.bi;
  if (p.style.tocEntry) while (doc.blocks[index + 1]?.kind === "paragraph" && (doc.blocks[index + 1] as Paragraph).style.tocEntry?.tocId === p.style.tocEntry.tocId && (doc.blocks[index + 1] as Paragraph).style.tocEntry) index++;
  return { object: null, index };
}

export interface CaptionSuggestion {
  label: string;
  position: "above" | "below";
  /** Is there an object to put it above of? */
  hasObject: boolean;
}

/** What the caption dialog starts with, or null where no caption can go. */
export function captionSuggestion(state: EditorState, objectId?: string | null): CaptionSuggestion | null {
  const place = captionPlace(state, objectId);
  if (!place) return null;
  const kind = place.object?.kind;
  return {
    label: kind === "table" ? "Table" : kind === "equation" ? "Equation" : "Figure",
    position: kind === "table" ? "above" : "below",
    hasObject: place.object !== null,
  };
}

const captionStyle = (sheet: Stylesheet): NamedStyle => ({
  id: CAPTION_STYLE_ID,
  name: "caption",
  basedOn: sheet.defaultStyleId,
  char: { fontSizePx: 12, italic: true, color: "#44546a" },
  para: { spaceAfterPx: 13 },
});

/** What stands between a caption's number and its text: a colon, unless it brings its own. */
export const captionTextAfterNumber = (text: string): string => {
  const t = text.trim();
  return t === "" ? "" : /^[:.,;)\-–—]/.test(t) ? (/^[–—-]/.test(t) ? ` ${t}` : t) : `: ${t}`;
};

export interface CaptionOptions {
  label: string;
  text?: string;
  /** Default: above a table, below anything else. */
  position?: "above" | "below";
  /** Put the number of the last heading of this level before the caption's: "Figure 2-1". */
  chapterLevel?: number;
}

/** Insert a caption for the object with this id, or for what the caret is in or after. */
export function insertCaptionCmd(opts: CaptionOptions, objectId?: string | null): Command {
  return (state) => {
    const place = captionPlace(state, objectId);
    const label = opts.label.trim();
    if (!place || label === "") return null;
    const { doc } = state;
    const { object } = place;
    const above = object !== null && (opts.position ?? (object.kind === "table" ? "above" : "below")) === "above";

    const before: Op[] = [];
    let sheet = sheetOf(state);
    let named = sheet.styles.find((s) => isCaptionStyle({ ...doc, stylesheet: sheet }, s.id));
    if (!named) {
      named = captionStyle(sheet);
      sheet = { ...sheet, styles: [...sheet.styles, named] };
      before.push({ type: "setStylesheet", stylesheet: sheet });
    }
    const resolved = resolveStyle(sheet, named.id);
    const char: CharStyle = { ...DEFAULT_CHAR_STYLE, ...resolved.char };
    const align = object && object.kind !== "table" ? object.align ?? (object.kind === "equation" ? "center" : "left") : undefined;
    const para: ParaStyle = {
      ...DEFAULT_PARA_STYLE, ...resolved.para, namedStyle: named.id,
      ...(align && align !== "left" ? { align } : {}),
      ...(above ? { keepWithNext: true } : {}),
    };

    const id = freshId();
    const number = freshId();
    const chapter = freshId();
    const { chapterLevel } = opts;
    const after = captionTextAfterNumber(opts.text ?? "");
    let end = 0;
    const ops = withFieldTexts(doc, (shown) => {
      const runs: Run[] = [
        { text: `${label} `, style: char },
        ...(chapterLevel !== undefined ? [fieldRun(chapter, char, shown.get(chapter)), { text: "-", style: char }] : []),
        fieldRun(number, char, shown.get(number)),
        ...(after ? [{ text: after, style: char }] : []),
      ];
      end = textOfRuns(runs).length;
      const block: Paragraph = { kind: "paragraph", id, revision: 0, runs, style: para };
      return [
        ...before,
        ...(chapterLevel !== undefined ? [setField(chapter, { type: "STYLEREF", level: chapterLevel, number: true })] : []),
        setField(number, captionNumberSpec(label, chapterLevel)),
        insertAt(place, above ? place.index : place.index + 1, block),
      ];
    });
    return tr(ops, caret(id, end), "command");
  };
}

function insertAt(place: CaptionPlace, index: number, block: Block): Op {
  if (!place.cell) return { type: "insertBlock", index, block };
  const { table, row, cell } = place.cell;
  const now = table.rows[row]!;
  const cells = now.cells.map((c, i) => (i === cell ? { ...c, blocks: [...c.blocks.slice(0, index), block, ...c.blocks.slice(index)] } : c));
  return { type: "setTableRow", tableId: table.id, rowIndex: row, row: { ...now, cells } };
}

/** Is this equation in a row with a number already? */
export function equationHasNumber(doc: Doc, equationId: string): boolean {
  const loc = locateBlock(doc, equationId, "equation");
  if (loc?.kind !== "cell" || loc.where !== "body") return false;
  const row = (doc.blocks[loc.bi] as TableBlock).rows[loc.ri]!;
  return row.cells.some((c) => c.blocks.some((b) => b.kind === "paragraph" && captionAt(doc, b.id) !== null));
}

/** Number an equation: "(1)" at the right margin. As Word users do it: a table without
 *  borders that has the equation in the middle and the number at the right, which every
 *  program shows alike. (Tab stops would need the equation to be inline, and so smaller.) */
export function numberEquationCmd(equationId: string): Command {
  return (state) => {
    const { doc } = state;
    const loc = locateBlock(doc, equationId, "equation");
    if (loc?.kind !== "top" || loc.where !== "body") return null;
    const sheet = sheetOf(state);
    const base = resolveStyle(sheet, sheet.defaultStyleId);
    const char: CharStyle = { ...DEFAULT_CHAR_STYLE, ...base.char };
    const para: ParaStyle = { ...DEFAULT_PARA_STYLE, ...base.para, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, namedStyle: sheet.defaultStyleId };
    const number = freshId();
    const ids = { table: freshId(), cells: [freshId(), freshId(), freshId()], left: freshId(), right: freshId() };
    let end = 0;
    const ops = withFieldTexts(doc, (shown) => {
      const runs: Run[] = [{ text: "(", style: char }, fieldRun(number, char, shown.get(number)), { text: ")", style: char }];
      end = textOfRuns(runs).length;
      const cell = (i: number, block: Block): TableBlock["rows"][number]["cells"][number] => ({ id: ids.cells[i]!, blocks: [block], borders: {}, vAlign: "center" });
      const table: TableBlock = {
        kind: "table", id: ids.table, revision: 0, colFractions: [0.12, 0.76, 0.12],
        rows: [{
          props: { cantSplit: true },
          cells: [
            cell(0, { kind: "paragraph", id: ids.left, revision: 0, runs: [{ text: "", style: char }], style: para }),
            cell(1, { ...loc.block, align: "center" }), // keeps its id, so that somebody editing it still finds it
            cell(2, { kind: "paragraph", id: ids.right, revision: 0, runs, style: { ...para, align: "right" } }),
          ],
        }],
      };
      return [
        setField(number, captionNumberSpec("Equation")),
        { type: "removeBlock", blockId: equationId },
        { type: "insertBlock", index: loc.index, block: table },
      ];
    });
    return tr(ops, caret(ids.right, end), "command");
  };
}

// ---------------------------------------------------------------------------
// Lists of captions

/** Insert a list of the captions with this label where the caret is. */
export function insertCaptionListCmd(label: string): Command {
  return (state) => {
    const { doc } = state;
    const loc = state.selection && locateParagraph(doc, state.selection.focus.blockId);
    if (label.trim() === "" || (loc && loc.kind !== "top" && !(loc.kind === "cell" && loc.where === "body"))) return null;
    let index = loc ? loc.bi : 0;
    // Before the caret's paragraph, as the table of contents; out of another list.
    const entryAt = (i: number): Paragraph["style"]["tocEntry"] => (doc.blocks[i]?.kind === "paragraph" ? (doc.blocks[i] as Paragraph).style.tocEntry : undefined);
    const inside = entryAt(index);
    if (inside) while (entryAt(index) && entryAt(index)!.tocId === inside.tocId) index++;
    const tocId = freshId();
    const instruction = buildTocInstruction({ useOutlineLevels: false, hyperlinks: true, hideInWeb: true, captions: { label: sequenceName(label) } });
    const entries = buildCaptionList(doc, tocId, instruction);
    return tr(
      [
        { type: "setTocInstruction", instruction, tocId },
        ...entries.map((block, k): Op => ({ type: "insertBlock", index: index + k, block })),
      ],
      caret(entries[0]!.id, 0),
      "command",
    );
  };
}

const entriesOf = (doc: Doc, tocId: string): { block: Paragraph; index: number }[] =>
  doc.blocks.flatMap((block, index) => (block.kind === "paragraph" && block.style.tocEntry?.tocId === tocId ? [{ block, index }] : []));

/** The ops that make a list what it would be if it were inserted now, or none if it is. */
function updateListOps(doc: Doc, tocId: string): Op[] {
  const instruction = doc.tocs?.[tocId]?.instruction;
  const old = entriesOf(doc, tocId);
  if (instruction === undefined || old.length === 0) return [];
  const { style, runs } = old[0]!.block;
  const { link: _, fieldId: __, ...char } = runs[0]?.style ?? DEFAULT_CHAR_STYLE;
  const fresh = buildCaptionList(doc, tocId, instruction, { levels: { 1: { char, para: style } } });
  const same = fresh.length === old.length && fresh.every((p, i) => {
    const was = old[i]!.block;
    return was.style.tocEntry!.targetId === p.style.tocEntry!.targetId && textOfRuns(was.runs) === textOfRuns(p.runs);
  });
  if (same) return [];
  return [
    ...old.map(({ block }): Op => ({ type: "removeBlock", blockId: block.id })),
    ...fresh.map((block, k): Op => ({ type: "insertBlock", index: old[0]!.index + k, block })),
  ];
}

/** Update a list of captions: those that are new come in, those that are gone go. */
export function updateCaptionListCmd(tocId: string): Command {
  return (state) => {
    const ops = updateListOps(state.doc, tocId);
    if (ops.length === 0) return null;
    const first = ops.find((op) => op.type === "insertBlock");
    return tr(ops, first ? caret(first.block.id, 0) : state.selection, "command");
  };
}

/** Update every list of captions. */
export function updateCaptionListsCmd(): Command {
  return (state) => {
    const ops: Op[] = [];
    let { doc } = state;
    for (const tocId of Object.keys(doc.tocs ?? {})) {
      const more = updateListOps(doc, tocId);
      ops.push(...more);
      doc = applyOps(doc, more);
    }
    if (ops.length === 0) return null;
    // The caret stays where it is, unless its paragraph was one of those replaced.
    const at = state.selection?.focus.blockId;
    const first = ops.find((op) => op.type === "insertBlock");
    return tr(ops, (at !== undefined && locateParagraph(doc, at)) || !first ? state.selection : caret(first.block.id, 0), "command");
  };
}

/** Take a list of captions out. */
export function removeCaptionListCmd(tocId: string): Command {
  return (state) => {
    const { doc } = state;
    const entries = entriesOf(doc, tocId);
    if (entries.length === 0) return null;
    const ops: Op[] = [
      ...entries.map(({ block }): Op => ({ type: "removeBlock", blockId: block.id })),
      { type: "setTocInstruction", instruction: null, tocId },
    ];
    const next = doc.blocks[entries[entries.length - 1]!.index + 1] ?? doc.blocks[entries[0]!.index - 1];
    return tr(ops, next?.kind === "paragraph" ? caret(next.id, 0) : null, "command");
  };
}

// ---------------------------------------------------------------------------
// Cross-references

/** How a cross-reference reads. */
export type ReferenceForm = "text" | "labelAndNumber" | "number" | "page" | "position";

/** The ways a reference to this can read, the usual one first. */
export function referenceForms(target: ReferenceTarget): ReferenceForm[] {
  switch (target.kind) {
    case "caption": return ["labelAndNumber", "number", "text", "page", "position"];
    case "heading": return target.number ? ["text", "number", "page", "position"] : ["text", "page", "position"];
    case "numbered": return ["number", "text", "page", "position"];
    case "footnote": case "endnote": return ["number", "page", "position"];
    case "bookmark": return ["text", "page", "position"];
  }
}

/** The stretch of the document that a reference points at. */
function referenceRange(doc: Doc, target: ReferenceTarget, form: ReferenceForm): BookmarkRange | null {
  const at = (start: number, end: number): BookmarkRange => ({ start: { blockId: target.blockId, offset: start }, end: { blockId: target.blockId, offset: end } });
  if (target.kind === "footnote" || target.kind === "endnote") return at(target.start ?? 0, target.end ?? 0);
  if (target.kind === "caption" && (form === "labelAndNumber" || form === "number")) {
    const caption = captionAt(doc, target.blockId);
    if (!caption) return null;
    if (form === "number") return at(caption.numberStart, caption.numberEnd);
    // "(1)" keeps both its brackets.
    const text = textOfRuns(caption.paragraph.runs);
    const bracket = text[caption.numberStart - 1] === "(" && text[caption.numberEnd] === ")" ? 1 : 0;
    return at(0, caption.numberEnd + bracket);
  }
  return { ...at(0, 0), whole: true };
}

const sameRange = (a: BookmarkRange, b: BookmarkRange): boolean =>
  a.start.blockId === b.start.blockId && a.end.blockId === b.end.blockId && a.start.offset === b.start.offset && a.end.offset === b.end.offset && a.whole === b.whole;

function referenceSpec(target: ReferenceTarget, form: ReferenceForm, bookmark: string): FieldSpec {
  if (form === "page") return { type: "PAGEREF", bookmark };
  if (form === "position") return { type: "REF", bookmark, show: "position" };
  if (target.kind === "footnote" || target.kind === "endnote") return { type: "NOTEREF", bookmark };
  if (form === "number" && target.kind !== "caption") return { type: "REF", bookmark, show: "relativeNumber" };
  return { type: "REF", bookmark };
}

/** Insert a cross-reference at the caret. `pageOf` gives the page a paragraph is on now. */
export function insertCrossReferenceCmd(target: ReferenceTarget, form: ReferenceForm, pageOf?: (blockId: string) => number | undefined): Command {
  return (state) => {
    const { doc } = state;
    const base = withSelectionDeleted(state);
    if (!base) return null;
    const inherited = fieldBaseStyle(doc, base.at.blockId, base.at.offset);
    if (!inherited) return null;
    const { footnoteRef: _, endnoteRef: __, equation: ___, symbol: ____, ...style } = inherited;
    if (inherited.footnoteRef || inherited.endnoteRef) delete style.verticalAlign;

    const ops = [...base.ops];
    let name = target.bookmark;
    if (name === undefined) {
      const range = referenceRange(doc, target, form);
      if (!range) return null;
      name = Object.entries(doc.bookmarks ?? {}).find(([n, r]) => isHiddenBookmark(n) && n.startsWith("_Ref") && sameRange(r, range))?.[0];
      if (name === undefined) {
        name = freshReferenceName(doc);
        // First, while the offsets are those of the document that it was chosen from.
        ops.unshift({ type: "setBookmark", name, range });
      }
    }
    const id = freshId();
    const spec = referenceSpec(target, form, name);
    let length = 0;
    const all = withFieldTexts(doc, (shown) => {
      const text = spec.type === "PAGEREF" ? String(pageOf?.(target.blockId) ?? 1) : shown.get(id);
      const run = fieldRun(id, style, text || target.text || "1");
      length = run.text.length;
      return [...ops, setField(id, spec), { type: "insertRuns", at: base.at, runs: [run] }];
    });
    return tr(all, caret(base.at.blockId, base.at.offset + length), "command");
  };
}

// ---------------------------------------------------------------------------
// Numbered headings

/** Number the headings, or take their numbers away. The numbers are those of a multilevel
 *  list that belongs to the heading styles, as in Word: a heading made later gets one. */
export function setHeadingNumberingCmd(kind: HeadingNumbering | "none"): Command {
  return (state) => {
    const { doc } = state;
    let sheet = sheetOf(state);
    const withThird = kind !== "none" && !headingStyles({ ...doc, stylesheet: sheet }).has(3) && sheet.styles.find((s) => s.id === "Heading2");
    if (withThird) {
      const third: NamedStyle = { id: "Heading3", name: "Heading 3", basedOn: "Heading2", char: { fontSizePx: 17 }, para: { spaceBeforePx: 12, spaceAfterPx: 4 } };
      const at = sheet.styles.indexOf(withThird) + 1;
      sheet = { ...sheet, styles: [...sheet.styles.slice(0, at), third, ...sheet.styles.slice(at)] };
    }
    const levels = headingStyles({ ...doc, stylesheet: sheet });
    if (levels.size === 0) return null;
    const levelOf = new Map([...levels].map(([level, s]) => [s.id, level - 1]));
    const had = new Set([HEADING_LIST_ID, ...[...levels.values()].flatMap((s) => s.para.list?.listId ?? [])]);

    const styles = sheet.styles.map((s): NamedStyle => {
      const level = levelOf.get(s.id);
      if (level === undefined) return s;
      const { list: _, ...para } = s.para;
      return { ...s, para: kind === "none" ? para : { ...para, list: { listId: HEADING_LIST_ID, level } } };
    });
    const ops: Op[] = [];
    if (kind !== "none") ops.push({ type: "setListDefinition", listId: HEADING_LIST_ID, def: headingListDefinition({ ...doc, stylesheet: sheet }, kind) });
    ops.push({ type: "setStylesheet", stylesheet: { ...sheet, styles } });
    for (const p of bodyParagraphs(doc)) {
      const level = p.style.namedStyle !== undefined ? levelOf.get(p.style.namedStyle) : undefined;
      const { list } = p.style;
      if (kind !== "none" && level !== undefined && (list?.listId !== HEADING_LIST_ID || list.level !== level)) {
        ops.push({ type: "setParaStyle", blockId: p.id, patch: { list: { listId: HEADING_LIST_ID, level } } });
      } else if (kind === "none" && list && had.has(list.listId)) {
        ops.push({ type: "setParaStyle", blockId: p.id, patch: { list: undefined } });
      }
    }
    return tr(ops, state.selection, "command");
  };
}
