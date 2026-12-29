// All mutation flows through operations. Applying an op returns the new document
// (structurally shared), the op's exact INVERSE (undo is free), and a position
// mapper so selections survive edits. This seam is also where OT/CRDT
// collaboration would slot in later.

import type { Stretch } from "../kept";
import type {
  BandContainer,
  Block,
  BookmarkRange,
  CharStyle,
  CustomBlock,
  Document,
  EquationBlock,
  FieldDef,
  ImageBlock,
  ParaStyle,
  Paragraph,
  Run,
  RowProps,
  SdtProps,
  ShapeBlock,
  TableBlock,
  TableCell,
  TableRow,
  Watermark,
} from "./document";
import { isForeignField } from "../fields";
import { own } from "../citations/clean";
import { BAND_CONTAINERS } from "./document";
import type { MathEquation } from "./math";
import { sdtPathEq } from "./sdt";
import { editTexts, innerParagraphs, stepOf, throughSteps } from "./innerText";
import { missingCell, rowChange, tableChange } from "./tableChange";
import { applyStyleOp } from "./styleOps";
import { DEFAULT_CHAR_STYLE } from "./defaults";
import { besideMark, isMark, isNewMark, noteOf, partMarkRuns } from "./marks";
import type { DocPosition } from "./position";
import {
  locateParagraph,
  paragraphAt,
  replaceParagraphAt,
  styleAtRuns,
  typingStyleAt,
  styleOfCharAt,
  textOfRuns,
  type ParaLocation,
} from "./text";

/** setImageProps payload. `wrap` and `anchor` are mutually-exclusive states, so
 *  each accepts `null` as an explicit "clear this field" sentinel (plain
 *  `undefined` means "leave unchanged", which exactOptionalPropertyTypes also
 *  needs to keep these distinguishable). */
export interface ImagePropsPatch {
  widthPx?: number;
  heightPx?: number;
  align?: ImageBlock["align"];
  /** Clockwise rotation in degrees (a:xfrm@rot). `null` clears it (mirrors the
   *  shape rotation patch). */
  rotation?: number | null;
  wrap?: ImageBlock["wrap"] | null;
  anchor?: ImageBlock["anchor"] | null;
  /** Crop insets (a:srcRect 0..1 fractions). `null` clears the crop. */
  crop?: ImageBlock["crop"] | null;
  /** Alternative text. `null` clears it. */
  alt?: string | null;
}

/** setShapeProps payload — the drawing-shape analog of ImagePropsPatch. `fill`,
 *  `stroke`, `rotation`, `wrap`, `anchor` and `text` accept `null` as an explicit
 *  "clear this field" sentinel (plain `undefined` means "leave unchanged", which
 *  exactOptionalPropertyTypes needs to keep distinguishable). widthPx/heightPx
 *  (drag-resize) + align come from PR 1; fill / stroke drive the PR 2 fill/outline
 *  UI; geometry (preset + adjust) and rotation let a shape's kind/orientation change
 *  in place; `wrap` and `anchor` are mutually-exclusive positioning states (mirror
 *  ImagePropsPatch, issue #217); `text` starts (or clears) the wps:txbx text body —
 *  the in-editor "Add text" / Insert Text Box authoring gesture (issue #235). */
export interface ShapePropsPatch {
  widthPx?: number;
  heightPx?: number;
  align?: ShapeBlock["align"];
  geometry?: ShapeBlock["geometry"];
  fill?: ShapeBlock["fill"] | null;
  stroke?: ShapeBlock["stroke"] | null;
  rotation?: number | null;
  wrap?: ShapeBlock["wrap"] | null;
  anchor?: ShapeBlock["anchor"] | null;
  text?: ShapeBlock["text"] | null;
  /** Alternative text. `null` clears it. */
  alt?: string | null;
}

/** setTableProps payload — table-LEVEL fields (w:tblPr): indent + the cascade
 *  defaults (borders/shading/cell margins). Each key follows the setImageProps
 *  convention: a value sets the field, `null` clears it, and an absent key leaves
 *  it unchanged (exactOptionalPropertyTypes keeps the two distinguishable). */
export interface TablePropsPatch {
  indentPx?: number | null;
  defaultBorders?: import("./document").TableBorders | null;
  defaultShading?: string | null;
  defaultCellMargin?: import("./document").CellMargin | null;
}

/** Clamp crop insets to the documented invariant — each in [0,1) with a non-empty
 *  visible window — so a malformed local/remote patch can't persist impossible
 *  values (negative, NaN, or a fully-collapsed window) in the shared model. */
function normalizeCrop(c: NonNullable<ImageBlock["crop"]>): NonNullable<ImageBlock["crop"]> {
  const clamp = (v: number): number => (Number.isFinite(v) ? Math.min(0.999, Math.max(0, v)) : 0);
  let { left, top, right, bottom } = { left: clamp(c.left), top: clamp(c.top), right: clamp(c.right), bottom: clamp(c.bottom) };
  if (left + right >= 1) {
    const k = 0.999 / (left + right);
    left *= k;
    right *= k;
  }
  if (top + bottom >= 1) {
    const k = 0.999 / (top + bottom);
    top *= k;
    bottom *= k;
  }
  return { left, top, right, bottom };
}

export type Op =
  /** `suggestion` is the id of the suggested insertion that the text is part of. `continues`: right
   *  before it is what the same person typed, and what others put there at that moment goes behind it. */
  | { type: "insertText"; at: DocPosition; text: string; style?: CharStyle; suggestion?: string; continues?: true }
  /** `back`: undoing puts text back that was deleted here, and what was on it returns. */
  | { type: "insertRuns"; at: DocPosition; runs: Run[]; suggestion?: string; back?: true; continues?: true }
  | { type: "deleteRange"; blockId: string; start: number; end: number }
  /** Restyle a paragraph by writing its runs. With `range`, only that stretch: this is
   *  what a restyle becomes when its paragraph has meanwhile been merged. */
  | { type: "setRuns"; blockId: string; runs: Run[]; range?: { start: number; end: number } }
  /** `unset` names fields to clear. A patch value of `undefined` clears too, but
   *  JSON drops it; wireOps() moves those here before an op leaves the process.
   *  `breakChanges` names what changes in the record of a section that ends here, for when
   *  somebody else changes it too (transform.ts); applying the op doesn't need it.
   *  completeOp() fills it in. */
  | { type: "setParaStyle"; blockId: string; patch: Partial<ParaStyle>; unset?: (keyof ParaStyle)[]; breakChanges?: string[] }
  /** `tailAfter` places the new paragraph after that sibling instead of right after the
   *  first half: undoing a merge puts back a paragraph that was further down. */
  | { type: "splitParagraph"; at: DocPosition; newBlockId: string; newStyle?: ParaStyle; newSdtPath?: string[]; tailAfter?: string; index?: number }
  /** Without `second`, merges whatever paragraph comes next. Commands leave it out;
   *  completeOp() fills it in before the op is shared. */
  | { type: "mergeParagraphs"; firstBlockId: string; second?: MergedParagraph }
  /** `after` and `before` name the blocks it goes between, null for the start and the end, for
   *  when others change what is further up (placeBlocks). Applying the op goes by `index` alone,
   *  as every version does. completeOp() fills them in.
   *  `moved`: this and a removeBlock together move a block. What others do in it meanwhile, and
   *  the comments and bookmarks on it, go with it. There `index` is where it was, and in a split
   *  where the divided block is, for those who move or insert blocks at the same time. */
  | { type: "insertBlock"; index: number; block: Block; where?: Container; after?: string | null; before?: string | null; moved?: true }
  | { type: "removeBlock"; blockId: string; moved?: true; index?: number }
  | { type: "setImageProps"; blockId: string; patch: ImagePropsPatch }
  | { type: "setShapeProps"; blockId: string; patch: ShapePropsPatch }
  | { type: "setEquation"; blockId: string; equation: MathEquation }
  | { type: "setEquationAlign"; blockId: string; align: "left" | "center" | "right" }
  | { type: "setEquationScale"; blockId: string; scale: number }
  | { type: "setCustomBlockData"; blockId: string; data: unknown }
  /** This and the next carry text that others may be changing. `change` says what of it is new,
   *  so that both can be kept (transformTables.ts); applying them doesn't need it. completeOp()
   *  fills it in. Without it, all of it counts as new. */
  | { type: "setTableRow"; tableId: string; rowIndex: number; row: TableRow; change?: TableChange }
  | { type: "setTableStructure"; tableId: string; rows: TableRow[]; colFractions?: number[]; change?: TableChange }
  | { type: "setTableStyleRef"; tableId: string; styleId: string | null; condOverrides?: import("./document").TableCondOverrides | null }
  | { type: "setTableColFractions"; blockId: string; fractions: number[] }
  | { type: "setTableWidthMode"; blockId: string; mode: TableBlock["widthMode"] }
  | { type: "setTablePreferredWidth"; blockId: string; width: TableBlock["preferredWidth"] | null }
  | { type: "setTableAlign"; blockId: string; align: TableBlock["align"] | null }
  | { type: "setTableProps"; blockId: string; patch: TablePropsPatch }
  | { type: "insertTableRow"; tableId: string; rowIndex: number; row: TableRow }
  | { type: "removeTableRow"; tableId: string; rowIndex: number }
  | { type: "setRowHeight"; tableId: string; rowIndex: number; height: NonNullable<RowProps["height"]> | null }
  | { type: "insertTableColumn"; tableId: string; colIndex: number; cells: TableCell[]; fractions?: number[] }
  | { type: "removeTableColumn"; tableId: string; colIndex: number }
  | { type: "setStylesheet"; stylesheet: import("./stylesheet").Stylesheet }
  /** Add, change or take away one style (see styleOps.ts). A new one goes at the end, or
   *  `before` another. `unused`: take it away only if nobody uses it, for undoing. */
  | { type: "setStyle"; id: string; style: import("./stylesheet").NamedStyle | null; before?: string; unused?: true }
  | { type: "setDefaultStyle"; id: string }
  | { type: "setTableStyleSheet"; tableStyles: Record<string, import("./tableStyles").TableStyle> }
  | { type: "setListDefinition"; listId: string; def: import("./lists").ListDefinition | null }
  /** `changes` names what it changes, like `breakChanges` in setParaStyle. */
  | { type: "setSectionProps"; geometry: SectionGeometry; changes?: string[] }
  | { type: "setSectionBand"; band: BandContainer; blocks: Block[] | null }
  | { type: "setWatermark"; watermark: Watermark | null }
  | { type: "setFootnote"; noteId: string; paras: Paragraph[] | null }
  | { type: "setEndnote"; noteId: string; paras: Paragraph[] | null }
  | { type: "setSdtProps"; id: string; props: SdtProps | null }
  | { type: "setField"; id: string; def: FieldDef | null }
  /** `lost`: it is sent along for those who don't have it (definitionOps). Where there is one
   *  under this tag, that one stays. */
  | { type: "setSource"; tag: string; source: import("../citations/types").Source | null; lost?: true }
  | { type: "setCitationSettings"; settings: import("../citations/types").CitationSettings | null }
  | { type: "setTocInstruction"; instruction: string | null }
  /** Of a further list, such as one of figures (`Document.tocs`). An operation of its own:
   *  a version that doesn't know it has to leave it, not take it for the table of contents. */
  | { type: "setTocList"; tocId: string; instruction: string | null }
  | { type: "setWordGoal"; words: number | null }
  | { type: "setBookmark"; name: string; range: BookmarkRange | null }
  /** `replaced`, where a version is restored: the paragraphs and tables that say something else
   *  now, for the edits of those who don't know of it yet (transformRestored.ts). `kept`: what is
   *  left of the text of those paragraphs. */
  | { type: "setDocument"; doc: Document; replaced?: string[]; kept?: Kept[] };

/** A paragraph that had `length` letters, and which of them it still has. */
export interface Kept {
  id: string;
  length: number;
  stretches: Stretch[];
}

/** Null takes a property away. */
export type CellPatch = { [K in Exclude<keyof TableCell, "id" | "blocks" | "colSpan" | "rowSpan">]?: TableCell[K] | null };

export interface TableChange {
  /** Properties of cells, by the cells' ids. */
  cells?: Record<string, CellPatch>;
  /** The blocks in cells that came, went or changed. */
  blocks?: string[];
  /** The rows from this one on came at the end. */
  added?: number;
  /** Properties of the row (setTableRow). */
  props?: { [K in keyof RowProps]?: RowProps[K] | null };
  /** Cells were merged or divided: which cell is now in the place of one that is gone, and
   *  where the text of paragraphs that went with it is now. */
  into?: Record<string, string>;
  joins?: Extract<Op, { type: "mergeParagraphs" }>[];
  /** A column went or came back. `id` is of a cell in it. */
  column?: { index: number; id: string; back: boolean };
  /** A row went or came, where a merged cell had to change with it. */
  row?: { index: number; back: boolean };
  /** What was done, in this order, to the text of tables that are in these cells (setTableRow).
   *  `blocks` names such a table as a whole, and two people can settle suggestions in it. */
  texts?: TextEdit[];
}
export type TextEdit = Extract<Op, { type: "insertRuns" | "deleteRange" | "setRuns" }>;

/** The paragraph a merge does away with. Edits made to it meanwhile can only follow
 *  its text if the op says where that went. */
export interface MergedParagraph {
  blockId: string;
  /** Where its text starts in the first paragraph (that one's length before). */
  offset: number;
  length: number;
  style: ParaStyle;
  /** The content controls it was in. */
  sdtPath?: string[];
}

/** Page-setup fields of the final section (`doc.section`). Bands are NOT here —
 *  they change through container ops; mid-document sections change through
 *  setParaStyle on their break paragraph's `sectionBreak.props`. */
export interface SectionGeometry {
  pageWidthPx: number;
  pageHeightPx: number;
  marginPx: { top: number; right: number; bottom: number; left: number };
  /** `null` = single column (the explicit "off" — SectionPatch distinguishes it
   *  from "inherit"). `sep`/`cols` carry the separator line and per-column
   *  widths respectively. */
  columns: { count: number; gapPx: number; sep?: boolean; cols?: import("./document").ColumnEntry[] } | null;
  /** `null` = continue numbering from the previous section. */
  pageNumberStart: number | null;
  /** `null` = 1, 2, 3. Absent = as it is (ops of clients that don't know it). */
  pageNumberFormat?: import("./document").PageNumFmt | null;
  /** `null` = inherit (center band in margin). px from page top to header top. */
  headerDistancePx: number | null;
  /** `null` = inherit (center band in margin). px from page bottom to footer bottom. */
  footerDistancePx: number | null;
  /** `null` = no page fill. "#rrggbb". */
  pageColorHex: string | null;
  /** `null` = no page border. */
  pageBorders: import("./document").PageBorders | null;
  /** OOXML w:sectPr/w:type for the section START. `null` = the default ("nextPage");
   *  "evenPage"/"oddPage" force the section's first page onto an even/odd page,
   *  "continuous" starts it right below the section before it. */
  breakType: import("./document").SectionBreakType | null;
  /** w:sectPr/w:lnNumType — line numbering in the margin. `null` = off. */
  lineNumbering: import("./document").LineNumbering | null;
}

/** Top-level block containers: the body, or one of the six margin-band stories
 *  (default header/footer + first/even variants). */
export type Container = "body" | BandContainer;

/** Text that an op puts in. */
export interface Inserted {
  at: DocPosition;
  length: number;
  suggestion?: string;
}
/** Where positions go. Of inserted text a suggestion has to know more: whether it is part of it.
 *  And a comment, what went or came back; without the inverse, only where. */
/** `still`: it leaves every position where it is. `steps`: what it does one after another, each of
 *  which such things have to go through by itself. */
export type MapPosition = ((pos: DocPosition) => DocPosition) & { still?: boolean; inserted?: Inserted; edit?: { op: Op; inverse?: Op }; steps?: MapPosition[] };

export function insertedBy(op: Op): Inserted | null {
  if (op.type !== "insertText" && op.type !== "insertRuns") return null;
  const length = op.type === "insertText" ? op.text.length : textOfRuns(op.runs).length;
  return { at: op.at, length, ...(op.suggestion !== undefined ? { suggestion: op.suggestion } : {}) };
}

export interface ApplyResult {
  doc: Document;
  inverse: Op;
  /** Remaps any stored position across this edit (selection, bookmarks). */
  mapPosition: MapPosition;
  dirtyBlockIds: string[];
}

// ---------------------------------------------------------------------------
// Run-list surgery (pure helpers)

/** Compare two w:sym markers by value (font + code point). */
function symbolEq(a: CharStyle["symbol"], b: CharStyle["symbol"]): boolean {
  if (!a || !b) return !a === !b;
  return a.font === b.font && a.char === b.char;
}

/** The fonts of a run, to tell whether somebody has changed them. */
export const fontNames = (s: Partial<CharStyle>): string => [s.fontFamily, s.fontFamilyComplexScript, s.fontFamilyEastAsia].join("|");

export function styleEq(a: CharStyle, b: CharStyle): boolean {
  return (
    a.fontFamily === b.fontFamily &&
    a.fontFamilyComplexScript === b.fontFamilyComplexScript &&
    a.fontFamilyEastAsia === b.fontFamilyEastAsia &&
    a.carried?.["w:rFonts"] === b.carried?.["w:rFonts"] &&
    a.carried?.["fonts"] === b.carried?.["fonts"] &&
    a.carried?.["theme"] === b.carried?.["theme"] &&
    a.fontSizePx === b.fontSizePx &&
    a.bold === b.bold &&
    a.italic === b.italic &&
    a.underline === b.underline &&
    a.underlineStyle === b.underlineStyle &&
    a.underlineColor === b.underlineColor &&
    a.strikethrough === b.strikethrough &&
    a.color === b.color &&
    !!a.hidden === !!b.hidden && // hidden runs must never merge with visible ones
    (a.letterSpacingPx ?? 0) === (b.letterSpacingPx ?? 0) &&
    a.highlightColor === b.highlightColor &&
    a.verticalAlign === b.verticalAlign &&
    !!a.caps === !!b.caps && // case transforms change the rendered glyphs — never merge across
    !!a.smallCaps === !!b.smallCaps &&
    a.link === b.link &&
    // Right-to-left decides in which order a run's neutral characters and its words are read. An explicit
    // off (w:rtl="0") overrides a style that is right-to-left, so it differs from no word on it too.
    a.rtl === b.rtl &&
    a.charStyleId === b.charStyleId &&
    !!a.highlightCleared === !!b.highlightCleared &&
    a.footnoteRef === b.footnoteRef && // adjacent refs must never merge into one run
    a.endnoteRef === b.endnoteRef &&
    !!a.noteMark === !!b.noteMark &&
    sdtPathEq(a.sdtPath, b.sdtPath) && // content-control boundaries (incl. nesting) survive normalization
    a.fieldId === b.fieldId && // inline-field boundaries survive normalization
    a.equation === b.equation && // inline equations are atomic — never merge (reference identity)
    // Minor run typography & effects (w:rPr extras) — compared so styled runs never
    // merge with plain ones (and a struck-through pair keeps its boundary).
    !!a.doubleStrikethrough === !!b.doubleStrikethrough &&
    (a.positionPx ?? 0) === (b.positionPx ?? 0) &&
    (a.kerningMinPx ?? 0) === (b.kerningMinPx ?? 0) &&
    (a.widthScalePct ?? 100) === (b.widthScalePct ?? 100) &&
    a.emphasisMark === b.emphasisMark &&
    !!a.outline === !!b.outline &&
    !!a.shadow === !!b.shadow &&
    !!a.emboss === !!b.emboss &&
    !!a.imprint === !!b.imprint &&
    // w:snapToGrid defaults ON, so compare with a true default — an explicit OFF
    // run must not merge with a plain (default-on) neighbour (issue #161).
    (a.snapToGrid ?? true) === (b.snapToGrid ?? true) &&
    (a.fitTextPx ?? 0) === (b.fitTextPx ?? 0) &&
    !!a.noProof === !!b.noProof &&
    langEq(a.lang, b.lang) && // proofing language (w:lang) — runs with different tags must not merge
    runBorderEq(a.runBorder, b.runBorder) &&
    symbolEq(a.symbol, b.symbol) // symbol glyphs (w:sym) carry font+codepoint — never merge with text
  );
}

/** Structural equality for proofing language (w:lang) — runs with different
 *  val/eastAsia/bidi tags must not merge; absent === absent. */
function langEq(a: CharStyle["lang"], b: CharStyle["lang"]): boolean {
  if (a === b) return true;
  if (!a || !b) return false;
  return a.val === b.val && a.eastAsia === b.eastAsia && a.bidi === b.bidi;
}

/** Structural equality for a run border (w:bdr) — runs with differently-styled
 *  borders must not merge, but two imported runs with identical borders may. */
function runBorderEq(a: CharStyle["runBorder"], b: CharStyle["runBorder"]): boolean {
  if (a === b) return true;
  if (!a || !b) return false;
  return a.color === b.color && a.widthPx === b.widthPx && a.style === b.style;
}

/** Merge equal-styled neighbors, drop empties. An all-empty paragraph keeps ONE
 *  empty run so the paragraph mark still carries a style (Word behavior). */
export function normalizeRuns(runs: Run[], fallback: CharStyle): Run[] {
  const nonEmpty = runs.filter((r) => r.text.length > 0);
  if (nonEmpty.length === 0) return [{ text: "", style: besideMark(runs[0]?.style ?? fallback, [], 0) }];
  const out: Run[] = [{ ...nonEmpty[0]! }];
  for (let i = 1; i < nonEmpty.length; i++) {
    const r = nonEmpty[i]!;
    const last = out[out.length - 1]!;
    if (styleEq(last.style, r.style)) last.text += r.text;
    else out.push({ ...r });
  }
  return out;
}

/** Split a run list at a UTF-16 offset. */
export function splitRunsAt(runs: Run[], offset: number): [Run[], Run[]] {
  const head: Run[] = [];
  const tail: Run[] = [];
  let cum = 0;
  for (const r of runs) {
    const end = cum + r.text.length;
    if (end <= offset) head.push(r);
    else if (cum >= offset) tail.push(r);
    else {
      head.push({ text: r.text.slice(0, offset - cum), style: r.style });
      tail.push({ text: r.text.slice(offset - cum), style: r.style });
    }
    cum = end;
  }
  return [head, tail];
}

export function sliceRuns(runs: Run[], start: number, end: number): Run[] {
  const [, fromStart] = splitRunsAt(runs, start);
  const [middle] = splitRunsAt(fromStart, end - start);
  return middle;
}

function fallbackStyle(runs: Run[], offset: number): CharStyle {
  return besideMark(styleAtRuns(runs, offset) ?? { ...DEFAULT_CHAR_STYLE }, runs, offset);
}

/** Text of these is written anew by the program the field belongs to, or by us. */
const isCited = (doc: Document, id: string | undefined): boolean =>
  id !== undefined && (doc.fields?.[id]?.spec?.type === "CITATION" || isForeignField(doc.fields?.[id]));

/** The style for text typed at the edge of a citation, which must not become part of it. */
function besideCitation(doc: Document, runs: Run[], offset: number, given: CharStyle | undefined): CharStyle | undefined {
  const style = given ?? styleAtRuns(runs, offset);
  const id = style?.fieldId;
  if (!style || !isCited(doc, id)) return given;
  if (offset > 0 && styleOfCharAt(runs, offset - 1)?.fieldId === id && styleOfCharAt(runs, offset)?.fieldId === id) return given;
  const { fieldId: _, ...beside } = style;
  return beside;
}

/** The style for text typed beside a mark (marks.ts), which must not become part of it. One that
 *  is new comes as text too. */
const besideMarks = (doc: Document, runs: Run[], offset: number, text: string, given: CharStyle | undefined): CharStyle | undefined =>
  !given || !isMark(given) || isNewMark(doc, runs, text, given) ? given : besideMark(given, runs, offset);

/** A restyle doesn't make text part of a citation or of a note's number: an editor that doesn't
 *  know `besideCitation` and `besideMarks` writes back what was typed beside one as if it were. */
function restyled(doc: Document, was: Run[], now: Run[]): Run[] {
  const cited = (r: Run): string | undefined => (isCited(doc, r.style.fieldId) ? `field ${r.style.fieldId}` : noteOf(r.style));
  if (!now.some(cited) || textOfRuns(was) !== textOfRuns(now)) return now;
  const before = new Set(was.map(cited));
  const out: Run[] = [];
  let changed = false;
  let [at, i, start] = [0, 0, 0]; // where was[i] starts
  for (const r of now) {
    const end = at + r.text.length;
    const id = cited(r);
    if (id === undefined || !before.has(id)) {
      out.push(r);
      at = end;
      continue;
    }
    while (at < end) {
      while (start + was[i]!.text.length <= at) start += was[i++]!.text.length;
      const to = Math.min(end, start + was[i]!.text.length);
      const { fieldId: _, ...unfielded } = r.style;
      const beside = noteOf(r.style) === id ? besideMark(r.style, now, at) : unfielded;
      const outside = cited(was[i]!) !== id;
      changed ||= outside;
      out.push({ text: r.text.slice(r.text.length - (end - at), r.text.length - (end - to)), style: outside ? beside : r.style });
      at = to;
    }
  }
  return changed ? normalizeRuns(out, out[0]!.style) : now;
}

/** The style to give along with text that takes the place of [start, end): without one it would
 *  become part of a field that begins or ends right there, and be gone when that is worked out. */
export function styleInPlaceOf(runs: Run[], start: number, end: number): CharStyle | undefined {
  const left = deleteInRuns(runs, start, end);
  const style = typingStyleAt(left, start);
  return style === styleAtRuns(left, start) ? undefined : style;
}

export function insertTextInRuns(runs: Run[], offset: number, text: string, style?: CharStyle): Run[] {
  const st = style ?? fallbackStyle(runs, offset);
  const [head, tail] = splitRunsAt(runs, offset);
  return normalizeRuns([...head, { text, style: st }, ...tail], st);
}

export function insertRunsInRuns(runs: Run[], offset: number, inserted: Run[]): Run[] {
  const [head, tail] = splitRunsAt(runs, offset);
  return normalizeRuns([...head, ...inserted, ...tail], fallbackStyle(runs, offset));
}

export function deleteInRuns(runs: Run[], start: number, end: number): Run[] {
  const [head, fromStart] = splitRunsAt(runs, start);
  const [, tail] = splitRunsAt(fromStart, end - start);
  return normalizeRuns([...head, ...tail], fallbackStyle(runs, start));
}

/** A reference to theme fonts ends with another font, and would keep the run apart from its neighbours. */
function patched(style: CharStyle, patch: Partial<CharStyle>): CharStyle {
  const out = { ...style, ...patch };
  if (out.carried && out.carried["fonts"] !== fontNames(out)) delete out.carried;
  return out;
}

export function applyStylePatchToRuns(
  runs: Run[],
  start: number,
  end: number,
  patch: Partial<CharStyle>,
): Run[] {
  const [head, fromStart] = splitRunsAt(runs, start);
  const [middle, tail] = splitRunsAt(fromStart, end - start);
  const styled = middle.map((r) => ({ text: r.text, style: patched(r.style, patch) }));
  return normalizeRuns([...head, ...styled, ...tail], fallbackStyle(runs, start));
}

/** Rewrite the TEXT of runs in [start,end) through `fn`, preserving each run's
 *  style. `fn` receives the whole covered string (so it can do context-aware
 *  transforms like sentence case) and must return a string of the SAME length —
 *  if the length changes the slice is left untouched (run offsets must stay
 *  stable). Used by change-case; transforms here are 1:1 per character. */
export function mapTextInRuns(
  runs: Run[],
  start: number,
  end: number,
  fn: (covered: string) => string,
): Run[] {
  const [head, fromStart] = splitRunsAt(runs, start);
  const [middle, tail] = splitRunsAt(fromStart, end - start);
  const original = middle.map((r) => r.text).join("");
  const next = fn(original);
  let i = 0;
  const out =
    next.length === original.length
      ? middle.map((r) => {
          const text = next.slice(i, i + r.text.length);
          i += r.text.length;
          return { text, style: r.style };
        })
      : middle;
  return normalizeRuns([...head, ...out, ...tail], fallbackStyle(runs, start));
}

// ---------------------------------------------------------------------------
// applyOp

const identity: MapPosition = Object.assign((p: DocPosition): DocPosition => p, { still: true });

/** Where `offset` is after `length` characters have taken the place of a range. */
export const pastRange = (offset: number, { start, end }: { start: number; end: number }, length: number): number =>
  offset >= end ? offset + length - (end - start) : offset > start ? Math.min(offset, start + length) : offset;

/** Content ops accept ANY paragraph (top-level or table cell). */
function mustLocate(doc: Document, blockId: string): { loc: ParaLocation; block: Paragraph } {
  const loc = locateParagraph(doc, blockId);
  if (!loc) throw new Error(`paragraph ${blockId} not found`);
  return { loc, block: paragraphAt(doc, loc) };
}

// ---- container plumbing: structural ops work on the body OR a band story ----

export function containerBlocks(doc: Document, where: Container): Block[] {
  return where === "body" ? doc.blocks : (doc.section[where] ?? []);
}

function withContainerBlocks(doc: Document, where: Container, blocks: Block[]): Document {
  if (where === "body") return { ...doc, blocks };
  return { ...doc, section: { ...doc.section, [where]: blocks } };
}

/** Which container holds this TOP-LEVEL block (paragraphs in table cells are
 *  not top-level and return null). */
export function containerOf(doc: Document, blockId: string): { where: Container; index: number } | null {
  for (const where of ["body", ...BAND_CONTAINERS] as Container[]) {
    const index = containerBlocks(doc, where).findIndex((b) => b.id === blockId);
    if (index >= 0) return { where, index };
  }
  return null;
}

export function tableById(doc: Document, blockId: string): TableBlock | undefined {
  const found = containerOf(doc, blockId);
  const block = found && containerBlocks(doc, found.where)[found.index];
  return block?.kind === "table" ? block : undefined;
}

function mustTable(doc: Document, blockId: string): { where: Container; bi: number; block: TableBlock } {
  const found = containerOf(doc, blockId);
  const block = found ? containerBlocks(doc, found.where)[found.index] : undefined;
  if (!found || !block || block.kind !== "table") throw new Error(`table ${blockId} not found`);
  return { where: found.where, bi: found.index, block };
}

function replaceTable(doc: Document, where: Container, bi: number, table: TableBlock): Document {
  const blocks = containerBlocks(doc, where).slice();
  blocks[bi] = { ...table, revision: table.revision + 1 };
  return withContainerBlocks(doc, where, blocks);
}

/** Path-clone a table (body or band) replacing one cell's block list
 *  (revision bumped). */
function replaceCellBlocks(
  doc: Document,
  where: Container,
  bi: number,
  ri: number,
  ci: number,
  cellBlocks: Block[],
): Document {
  const blocks = containerBlocks(doc, where).slice();
  const table = blocks[bi] as TableBlock;
  const rows = table.rows.slice();
  const row = { ...rows[ri]!, cells: rows[ri]!.cells.slice() };
  row.cells[ci] = { ...row.cells[ci]!, blocks: cellBlocks };
  rows[ri] = row;
  blocks[bi] = { ...table, rows, revision: table.revision + 1 };
  return withContainerBlocks(doc, where, blocks);
}

/** Path-clone a top-level drawing shape (body or band) replacing its text box
 *  body's paragraph list (revision bumped). Mirrors replaceCellBlocks for the
 *  wps:txbx sub-flow — editable text boxes (issue #219). */
function replaceShapeTextBlocks(
  doc: Document,
  where: Container,
  bi: number,
  textBlocks: Paragraph[],
): Document {
  const blocks = containerBlocks(doc, where).slice();
  const shape = blocks[bi] as ShapeBlock;
  blocks[bi] = { ...shape, text: { ...shape.text!, blocks: textBlocks }, revision: shape.revision + 1 };
  return withContainerBlocks(doc, where, blocks);
}

/** First caret-capable paragraph in a set of rows (cells may start with images). */
export function firstParagraphInRows(rows: TableRow[]): Paragraph | undefined {
  for (const row of rows) {
    for (const cell of row.cells) {
      for (const b of cell.blocks) if (b.kind === "paragraph") return b;
    }
  }
  return undefined;
}

/** Find an image block anywhere editable: top-level containers or table cells. */
export type ImageLocation =
  | { kind: "top"; where: Container; index: number; image: ImageBlock }
  | { kind: "cell"; bi: number; ri: number; ci: number; ii: number; image: ImageBlock };

export function locateImage(doc: Document, blockId: string): ImageLocation | null {
  const found = containerOf(doc, blockId);
  if (found) {
    const block = containerBlocks(doc, found.where)[found.index];
    if (block?.kind === "image") return { kind: "top", where: found.where, index: found.index, image: block };
    return null;
  }
  for (let bi = 0; bi < doc.blocks.length; bi++) {
    const b = doc.blocks[bi]!;
    if (b.kind !== "table") continue;
    for (let ri = 0; ri < b.rows.length; ri++) {
      const row = b.rows[ri]!;
      for (let ci = 0; ci < row.cells.length; ci++) {
        const cell = row.cells[ci]!;
        for (let ii = 0; ii < cell.blocks.length; ii++) {
          const cb = cell.blocks[ii]!;
          if (cb.kind === "image" && cb.id === blockId) return { kind: "cell", bi, ri, ci, ii, image: cb };
        }
      }
    }
  }
  return null;
}

/** Where a block lives: top-level in a container (body or a header/footer band)
 *  or one level deep in a table cell. The path carries the container so callers
 *  can clone the right story. */
export type BlockLocation<B extends Block> =
  | { kind: "top"; where: Container; index: number; block: B }
  | { kind: "cell"; where: Container; bi: number; ri: number; ci: number; ii: number; block: B };

/** Find a block of a given kind anywhere editable — a top-level block of any
 *  container (body or a header/footer band) OR a block nested one level deep in
 *  a table cell (of a body OR band table). The container-aware generalization of
 *  locateImage; equation editing/alignment/deletion resolve through it so display
 *  equations imported into cells or bands stay live. Returns null when no block
 *  with that id and kind exists. */
export function locateBlock<K extends Block["kind"]>(
  doc: Document,
  blockId: string,
  blockKind: K,
): BlockLocation<Extract<Block, { kind: K }>> | null {
  type B = Extract<Block, { kind: K }>;
  const found = containerOf(doc, blockId);
  if (found) {
    const block = containerBlocks(doc, found.where)[found.index];
    if (block?.kind === blockKind) {
      return { kind: "top", where: found.where, index: found.index, block: block as B };
    }
    return null; // id is a top-level block, but not of the requested kind
  }
  // Not top-level — scan table cells in the body and every band story.
  for (const where of ["body", ...BAND_CONTAINERS] as Container[]) {
    const blocks = containerBlocks(doc, where);
    for (let bi = 0; bi < blocks.length; bi++) {
      const b = blocks[bi]!;
      if (b.kind !== "table") continue;
      for (let ri = 0; ri < b.rows.length; ri++) {
        const row = b.rows[ri]!;
        for (let ci = 0; ci < row.cells.length; ci++) {
          const cell = row.cells[ci]!;
          for (let ii = 0; ii < cell.blocks.length; ii++) {
            const cb = cell.blocks[ii]!;
            if (cb.kind === blockKind && cb.id === blockId) {
              return { kind: "cell", where, bi, ri, ci, ii, block: cb as B };
            }
          }
        }
      }
    }
  }
  return null;
}

/** Locate a display-equation block anywhere editable (body / band / table cell). */
export function locateEquation(doc: Document, blockId: string): BlockLocation<EquationBlock> | null {
  return locateBlock(doc, blockId, "equation");
}

/** Locate a drawing-shape block anywhere editable (body / band / table cell). */
export function locateShape(doc: Document, blockId: string): BlockLocation<ShapeBlock> | null {
  return locateBlock(doc, blockId, "shape");
}

/** Path-clone the document replacing a located block in place (top-level in any
 *  container, or one level deep in a table cell). */
function replaceLocatedBlock(doc: Document, loc: BlockLocation<Block>, block: Block): Document {
  if (loc.kind === "top") {
    const blocks = containerBlocks(doc, loc.where).slice();
    blocks[loc.index] = block;
    return withContainerBlocks(doc, loc.where, blocks);
  }
  const table = containerBlocks(doc, loc.where)[loc.bi] as TableBlock;
  const cellBlocks = table.rows[loc.ri]!.cells[loc.ci]!.blocks.slice();
  cellBlocks[loc.ii] = block;
  return replaceCellBlocks(doc, loc.where, loc.bi, loc.ri, loc.ci, cellBlocks);
}

/** The table's true grid-column count: the widest row measured in GRID columns,
 *  not cells — colSpan widens a cell and a rowSpan from an earlier row leaves a
 *  hole that this row's cells shift past (HTML table model). Counting cells
 *  alone undercounts any row with a colSpan or a vertical-merge hole. */
export function gridColumnCount(t: TableBlock): number {
  let maxCols = 1;
  const rowsRemaining: number[] = [];
  for (const row of t.rows) {
    let col = 0;
    for (const cell of row.cells) {
      while ((rowsRemaining[col] ?? 0) > 0) col++;
      const span = Math.max(1, cell.colSpan ?? 1);
      const rowSpan = Math.max(1, cell.rowSpan ?? 1);
      if (rowSpan > 1) for (let k = 0; k < span; k++) rowsRemaining[col + k] = rowSpan;
      col += span;
    }
    maxCols = Math.max(maxCols, col);
    for (let c = 0; c < rowsRemaining.length; c++) if (rowsRemaining[c]! > 0) rowsRemaining[c]!--;
  }
  return maxCols;
}

/** Column fractions normalized to the table's column count. */
export function effectiveFractions(t: TableBlock): number[] {
  const n = gridColumnCount(t);
  if (t.colFractions && t.colFractions.length === n) return t.colFractions;
  return Array.from({ length: n }, () => 1 / n);
}

const withChange = (change: TableChange | undefined): { change?: TableChange } => (change ? { change } : {});

function bump(block: Paragraph, runs: Run[]): Paragraph {
  return { ...block, runs, revision: block.revision + 1 };
}

/** The blocks that one at `index` goes between. */
export const neighbours = (blocks: readonly Block[], index: number): { after?: string | null; before?: string | null } => {
  const after = index > 0 ? blocks[index - 1]?.id : null;
  const before = index < blocks.length ? blocks[index]?.id : null;
  return { ...(after !== undefined ? { after } : {}), ...(before !== undefined ? { before } : {}) };
};

/** The properties in which two setups of a section differ. */
function changesOf(was: Record<string, unknown>, now: Record<string, unknown>): string[] {
  const differs = (k: string): boolean => was[k] !== now[k] && JSON.stringify(was[k]) !== JSON.stringify(now[k]);
  return [...new Set([...Object.keys(was), ...Object.keys(now)])].filter(differs);
}

/** The same for the records of two breaks, `type` among them. */
const changesOfBreak = (a: ParaStyle["sectionBreak"], b: ParaStyle["sectionBreak"]): { breakChanges?: string[] } =>
  a && b ? { breakChanges: changesOf({ ...a.props, type: a.type }, { ...b.props, type: b.type }) } : {};

export function applyOp(doc: Document, op: Op): ApplyResult {
  switch (op.type) {
    case "insertText": {
      const { loc, block } = mustLocate(doc, op.at.blockId);
      const runs = insertTextInRuns(block.runs, op.at.offset, op.text, besideMarks(doc, block.runs, op.at.offset, op.text, besideCitation(doc, block.runs, op.at.offset, op.style)));
      const len = op.text.length;
      return {
        doc: replaceParagraphAt(doc, loc, bump(block, runs)),
        inverse: { type: "deleteRange", blockId: block.id, start: op.at.offset, end: op.at.offset + len },
        mapPosition: Object.assign((p: DocPosition) =>
          p.blockId === block.id && p.offset >= op.at.offset
            ? { blockId: p.blockId, offset: p.offset + len }
            : p, { inserted: insertedBy(op)! }),
        dirtyBlockIds: [block.id],
      };
    }

    case "insertRuns": {
      const { loc, block } = mustLocate(doc, op.at.blockId);
      const len = textOfRuns(op.runs).length;
      const beside = noteOf(styleOfCharAt(block.runs, op.at.offset - 1)) ?? noteOf(styleOfCharAt(block.runs, op.at.offset));
      const runs = insertRunsInRuns(block.runs, op.at.offset, partMarkRuns(op.runs, beside));
      return {
        doc: replaceParagraphAt(doc, loc, bump(block, runs)),
        inverse: { type: "deleteRange", blockId: block.id, start: op.at.offset, end: op.at.offset + len },
        mapPosition: Object.assign((p: DocPosition) =>
          p.blockId === block.id && p.offset >= op.at.offset
            ? { blockId: p.blockId, offset: p.offset + len }
            : p, { inserted: insertedBy(op)! }),
        dirtyBlockIds: [block.id],
      };
    }

    case "deleteRange": {
      const { loc, block } = mustLocate(doc, op.blockId);
      const removed = sliceRuns(block.runs, op.start, op.end);
      const runs = deleteInRuns(block.runs, op.start, op.end);
      const len = op.end - op.start;
      return {
        doc: replaceParagraphAt(doc, loc, bump(block, runs)),
        inverse: { type: "insertRuns", at: { blockId: block.id, offset: op.start }, runs: removed, back: true },
        mapPosition: (p) => {
          if (p.blockId !== block.id || p.offset <= op.start) return p;
          return { blockId: p.blockId, offset: p.offset >= op.end ? p.offset - len : op.start };
        },
        dirtyBlockIds: [block.id],
      };
    }

    case "setRuns": {
      const { loc, block } = mustLocate(doc, op.blockId);
      if (op.range) {
        const { start, end } = op.range;
        const was = sliceRuns(block.runs, start, end);
        const runs = insertRunsInRuns(deleteInRuns(block.runs, start, end), start, partMarkRuns(restyled(doc, was, op.runs)));
        const length = textOfRuns(op.runs).length;
        return {
          doc: replaceParagraphAt(doc, loc, bump(block, runs)),
          inverse: length === 0
            ? { type: "insertRuns", at: { blockId: block.id, offset: start }, runs: was, back: true }
            : { type: "setRuns", blockId: block.id, runs: was, range: { start, end: start + length } },
          mapPosition: length === end - start ? identity : (p) => (p.blockId === block.id ? { ...p, offset: pastRange(p.offset, op.range!, length) } : p),
          dirtyBlockIds: [block.id],
        };
      }
      return {
        doc: replaceParagraphAt(doc, loc, bump(block, partMarkRuns(restyled(doc, block.runs, op.runs)))),
        inverse: { type: "setRuns", blockId: block.id, runs: block.runs },
        mapPosition: identity, // without a range, callers use setRuns for length-preserving restyles
        dirtyBlockIds: [block.id],
      };
    }

    case "setParaStyle": {
      const { loc, block } = mustLocate(doc, op.blockId);
      const oldPatch: Partial<ParaStyle> = {};
      for (const key of Object.keys(op.patch) as (keyof ParaStyle)[]) {
        // @ts-expect-error — keyed copy of the previous values for the inverse
        oldPatch[key] = block.style[key];
      }
      const style = { ...block.style, ...op.patch };
      for (const key of op.unset ?? []) {
        // @ts-expect-error — keyed copy of the previous values for the inverse
        oldPatch[key] = block.style[key];
        delete style[key];
      }
      const styled: Paragraph = {
        ...block,
        style,
        revision: block.revision + 1,
      };
      return {
        doc: replaceParagraphAt(doc, loc, styled),
        inverse: { type: "setParaStyle", blockId: block.id, patch: oldPatch, ...changesOfBreak(block.style.sectionBreak, op.patch.sectionBreak) },
        mapPosition: identity,
        dirtyBlockIds: [block.id],
      };
    }

    case "splitParagraph": {
      const loc = locateParagraph(doc, op.at.blockId);
      if (!loc) throw new Error(`paragraph ${op.at.blockId} not found`);
      const block = paragraphAt(doc, loc);
      const [headRuns, tailRuns] = splitRunsAt(block.runs, op.at.offset);
      const carry = fallbackStyle(block.runs, op.at.offset);
      const head = bump(block, normalizeRuns(headRuns, carry));
      const tail: Paragraph = {
        kind: "paragraph",
        id: op.newBlockId,
        revision: 0,
        runs: normalizeRuns(tailRuns, carry),
        style: op.newStyle ?? { ...block.style },
        // The tail's block-level content control is declared by the op (the split
        // command carries the source paragraph's path; the merge inverse restores
        // the original tail's). Absent → the tail belongs to no block control.
        ...(op.newSdtPath?.length ? { sdtPath: op.newSdtPath } : {}),
      };
      const divided = <T extends Block>(siblings: readonly T[], i: number): (T | Paragraph)[] => {
        const list: (T | Paragraph)[] = siblings.slice();
        list[i] = head;
        const after = op.tailAfter === undefined ? i : siblings.findIndex((b) => b.id === op.tailAfter);
        list.splice((after < i ? i : after) + 1, 0, tail);
        return list;
      };
      let next: Document;
      if (loc.kind === "cell") {
        const table = containerBlocks(doc, loc.where)[loc.bi] as TableBlock;
        const cellBlocks = divided(table.rows[loc.ri]!.cells[loc.ci]!.blocks, loc.pi);
        next = replaceCellBlocks(doc, loc.where, loc.bi, loc.ri, loc.ci, cellBlocks);
      } else if (loc.kind === "footnote") {
        const paras = divided(doc.footnotes![loc.noteId]!, loc.pi);
        next = { ...doc, footnotes: { ...doc.footnotes, [loc.noteId]: paras } };
      } else if (loc.kind === "endnote") {
        const paras = divided(doc.endnotes![loc.noteId]!, loc.pi);
        next = { ...doc, endnotes: { ...doc.endnotes, [loc.noteId]: paras } };
      } else if (loc.kind === "shape") {
        // Split a paragraph inside a shape's text box body (wps:txbx sub-flow).
        const shape = containerBlocks(doc, loc.where)[loc.bi] as ShapeBlock;
        const textBlocks = divided(shape.text!.blocks, loc.pi);
        next = replaceShapeTextBlocks(doc, loc.where, loc.bi, textBlocks);
      } else {
        const where: Container = loc.kind === "band" ? loc.band : "body";
        const blocks = divided(containerBlocks(doc, where), loc.bi);
        next = withContainerBlocks(doc, where, blocks);
      }
      return {
        doc: next,
        inverse: { type: "mergeParagraphs", firstBlockId: block.id, second: { blockId: op.newBlockId, offset: op.at.offset, length: textOfRuns(tail.runs).length, style: tail.style, ...(tail.sdtPath ? { sdtPath: tail.sdtPath } : {}) } },
        mapPosition: (p) =>
          p.blockId === block.id && p.offset >= op.at.offset
            ? { blockId: op.newBlockId, offset: p.offset - op.at.offset }
            : p,
        dirtyBlockIds: [block.id, op.newBlockId],
      };
    }

    case "mergeParagraphs": {
      const loc = locateParagraph(doc, op.firstBlockId);
      if (!loc) throw new Error(`paragraph ${op.firstBlockId} not found`);
      const block = paragraphAt(doc, loc);
      // The named paragraph, even if a concurrent edit put something in between.
      const indexOfSecond = (siblings: readonly Block[], i: number): number =>
        op.second ? siblings.findIndex((b) => b.id === op.second!.blockId) : i + 1;
      let tailAfter: string | undefined;
      const joined = <T extends Block>(siblings: readonly T[], i: number, merged: T): T[] => {
        const list = siblings.slice();
        const j = indexOfSecond(siblings, i);
        if (j > i + 1) tailAfter = siblings[j - 1]!.id;
        list[i] = merged;
        list.splice(j, 1);
        return list;
      };
      let nextPara: Paragraph;
      if (loc.kind === "cell") {
        const table = containerBlocks(doc, loc.where)[loc.bi] as TableBlock;
        const siblings = table.rows[loc.ri]!.cells[loc.ci]!.blocks;
        const candidate = siblings[indexOfSecond(siblings, loc.pi)];
        if (!candidate || candidate.kind !== "paragraph") {
          throw new Error("mergeParagraphs: no next paragraph in cell");
        }
        nextPara = candidate;
      } else if (loc.kind === "footnote") {
        const siblings = doc.footnotes![loc.noteId]!;
        const candidate = siblings[indexOfSecond(siblings, loc.pi)];
        if (!candidate) throw new Error("mergeParagraphs: no next paragraph in footnote");
        nextPara = candidate;
      } else if (loc.kind === "endnote") {
        const siblings = doc.endnotes![loc.noteId]!;
        const candidate = siblings[indexOfSecond(siblings, loc.pi)];
        if (!candidate) throw new Error("mergeParagraphs: no next paragraph in endnote");
        nextPara = candidate;
      } else if (loc.kind === "shape") {
        const shape = containerBlocks(doc, loc.where)[loc.bi] as ShapeBlock;
        const siblings = shape.text!.blocks;
        const candidate = siblings[indexOfSecond(siblings, loc.pi)];
        if (!candidate) throw new Error("mergeParagraphs: no next paragraph in shape text");
        nextPara = candidate;
      } else {
        const where: Container = loc.kind === "band" ? loc.band : "body";
        const siblings = containerBlocks(doc, where);
        const candidate = siblings[indexOfSecond(siblings, loc.bi)];
        if (!candidate || candidate.kind !== "paragraph") {
          throw new Error("mergeParagraphs: no next paragraph");
        }
        nextPara = candidate;
      }
      if (nextPara.id === block.id) throw new Error("mergeParagraphs: a paragraph can't be merged into itself");
      const headLen = textOfRuns(block.runs).length;
      const merged = bump(
        block,
        normalizeRuns([...block.runs, ...nextPara.runs], fallbackStyle(block.runs, headLen)),
      );
      let next: Document;
      if (loc.kind === "cell") {
        const table = containerBlocks(doc, loc.where)[loc.bi] as TableBlock;
        const cellBlocks = joined(table.rows[loc.ri]!.cells[loc.ci]!.blocks, loc.pi, merged);
        next = replaceCellBlocks(doc, loc.where, loc.bi, loc.ri, loc.ci, cellBlocks);
      } else if (loc.kind === "footnote") {
        const paras = joined(doc.footnotes![loc.noteId]!, loc.pi, merged);
        next = { ...doc, footnotes: { ...doc.footnotes, [loc.noteId]: paras } };
      } else if (loc.kind === "endnote") {
        const paras = joined(doc.endnotes![loc.noteId]!, loc.pi, merged);
        next = { ...doc, endnotes: { ...doc.endnotes, [loc.noteId]: paras } };
      } else if (loc.kind === "shape") {
        const shape = containerBlocks(doc, loc.where)[loc.bi] as ShapeBlock;
        const textBlocks = joined(shape.text!.blocks, loc.pi, merged);
        next = replaceShapeTextBlocks(doc, loc.where, loc.bi, textBlocks);
      } else {
        const where: Container = loc.kind === "band" ? loc.band : "body";
        const blocks = joined(containerBlocks(doc, where), loc.bi, merged);
        next = withContainerBlocks(doc, where, blocks);
      }
      return {
        doc: next,
        inverse: {
          type: "splitParagraph",
          at: { blockId: block.id, offset: headLen },
          newBlockId: nextPara.id,
          newStyle: nextPara.style,
          // Restore the merged-away tail's block-level control on undo.
          ...(nextPara.sdtPath?.length ? { newSdtPath: nextPara.sdtPath } : {}),
          ...(tailAfter !== undefined ? { tailAfter } : {}),
        },
        mapPosition: (p) =>
          p.blockId === nextPara.id ? { blockId: block.id, offset: headLen + p.offset } : p,
        dirtyBlockIds: [block.id, nextPara.id],
      };
    }

    case "insertBlock": {
      const where = op.where ?? "body";
      const blocks = containerBlocks(doc, where).slice();
      blocks.splice(op.index, 0, op.block);
      return {
        doc: withContainerBlocks(doc, where, blocks),
        inverse: { type: "removeBlock", blockId: op.block.id, ...(op.moved ? { moved: true, index: op.index } : {}) },
        mapPosition: identity,
        dirtyBlockIds: [op.block.id],
      };
    }

    case "removeBlock": {
      const found = containerOf(doc, op.blockId);
      if (!found) throw new Error(`block ${op.blockId} not found`);
      const blocks = containerBlocks(doc, found.where).slice();
      const block = blocks[found.index]!;
      blocks.splice(found.index, 1);
      const neighbor = blocks[Math.min(found.index, blocks.length - 1)];
      return {
        doc: withContainerBlocks(doc, found.where, blocks),
        inverse: { type: "insertBlock", index: found.index, block, where: found.where, ...neighbours(blocks, found.index), ...(op.moved ? { moved: true } : {}) },
        mapPosition: (p) =>
          p.blockId === op.blockId && neighbor && !op.moved
            ? { blockId: neighbor.id, offset: 0 }
            : p,
        dirtyBlockIds: [op.blockId],
      };
    }

    case "setImageProps": {
      const loc = locateImage(doc, op.blockId);
      if (!loc) throw new Error(`image ${op.blockId} not found`);
      const block = loc.image;
      // Inverse restores prior values; a field absent before is cleared (null)
      // on undo. wrap/anchor use null to mean "clear" (they're exclusive states).
      const oldPatch: ImagePropsPatch = {};
      if (op.patch.widthPx !== undefined) oldPatch.widthPx = block.widthPx;
      if (op.patch.heightPx !== undefined) oldPatch.heightPx = block.heightPx;
      if (op.patch.align !== undefined) oldPatch.align = block.align;
      if (op.patch.rotation !== undefined) oldPatch.rotation = block.rotation ?? null;
      if (op.patch.wrap !== undefined) oldPatch.wrap = block.wrap ?? null;
      if (op.patch.anchor !== undefined) oldPatch.anchor = block.anchor ?? null;
      if (op.patch.crop !== undefined) oldPatch.crop = block.crop ?? null;
      if (op.patch.alt !== undefined) oldPatch.alt = block.alt ?? null;
      const updated: ImageBlock = { ...block, revision: block.revision + 1 };
      if (op.patch.alt !== undefined) {
        if (op.patch.alt === null) delete updated.alt;
        else updated.alt = op.patch.alt;
      }
      if (op.patch.widthPx !== undefined) updated.widthPx = op.patch.widthPx;
      if (op.patch.heightPx !== undefined) updated.heightPx = op.patch.heightPx;
      if (op.patch.align !== undefined) updated.align = op.patch.align;
      if (op.patch.rotation !== undefined) {
        if (op.patch.rotation === null) delete updated.rotation;
        else updated.rotation = op.patch.rotation;
      }
      if (op.patch.wrap !== undefined) {
        if (op.patch.wrap === null) delete updated.wrap;
        else updated.wrap = op.patch.wrap;
      }
      if (op.patch.anchor !== undefined) {
        if (op.patch.anchor === null) delete updated.anchor;
        else updated.anchor = op.patch.anchor;
      }
      if (op.patch.crop !== undefined) {
        if (op.patch.crop === null) delete updated.crop;
        else updated.crop = normalizeCrop(op.patch.crop);
      }
      let next: Document;
      if (loc.kind === "top") {
        const blocks = containerBlocks(doc, loc.where).slice();
        blocks[loc.index] = updated;
        next = withContainerBlocks(doc, loc.where, blocks);
      } else {
        const table = doc.blocks[loc.bi] as TableBlock;
        const cellBlocks = table.rows[loc.ri]!.cells[loc.ci]!.blocks.slice();
        cellBlocks[loc.ii] = updated;
        next = replaceCellBlocks(doc, "body", loc.bi, loc.ri, loc.ci, cellBlocks); // locateImage cells are body-only

      }
      return {
        doc: next,
        inverse: { type: "setImageProps", blockId: op.blockId, patch: oldPatch },
        mapPosition: identity,
        dirtyBlockIds: [op.blockId],
      };
    }

    case "setShapeProps": {
      // Cell-aware (like setImageProps): shapes inside table cells resize/align too.
      const loc = locateShape(doc, op.blockId);
      if (!loc) throw new Error(`shape ${op.blockId} not found`);
      const block = loc.block;
      // Inverse restores prior values; a field absent before is cleared (null) on
      // undo. fill/stroke/wrap/anchor use null to mean "clear" (mirrors the image
      // reducer; wrap/anchor are exclusive states).
      const oldPatch: ShapePropsPatch = {};
      if (op.patch.widthPx !== undefined) oldPatch.widthPx = block.widthPx;
      if (op.patch.heightPx !== undefined) oldPatch.heightPx = block.heightPx;
      if (op.patch.align !== undefined) oldPatch.align = block.align;
      if (op.patch.geometry !== undefined) oldPatch.geometry = block.geometry;
      if (op.patch.fill !== undefined) oldPatch.fill = block.fill ?? null;
      if (op.patch.stroke !== undefined) oldPatch.stroke = block.stroke ?? null;
      if (op.patch.rotation !== undefined) oldPatch.rotation = block.rotation ?? null;
      if (op.patch.wrap !== undefined) oldPatch.wrap = block.wrap ?? null;
      if (op.patch.anchor !== undefined) oldPatch.anchor = block.anchor ?? null;
      if (op.patch.text !== undefined) oldPatch.text = block.text ?? null;
      if (op.patch.alt !== undefined) oldPatch.alt = block.alt ?? null;
      const updated: ShapeBlock = { ...block, revision: block.revision + 1 };
      if (op.patch.alt !== undefined) {
        if (op.patch.alt === null) delete updated.alt;
        else updated.alt = op.patch.alt;
      }
      if (op.patch.widthPx !== undefined) updated.widthPx = op.patch.widthPx;
      if (op.patch.heightPx !== undefined) updated.heightPx = op.patch.heightPx;
      if (op.patch.align !== undefined) updated.align = op.patch.align;
      if (op.patch.geometry !== undefined) updated.geometry = op.patch.geometry;
      if (op.patch.fill !== undefined) {
        if (op.patch.fill === null) delete updated.fill;
        else updated.fill = op.patch.fill;
      }
      if (op.patch.stroke !== undefined) {
        if (op.patch.stroke === null) delete updated.stroke;
        else updated.stroke = op.patch.stroke;
      }
      if (op.patch.rotation !== undefined) {
        if (op.patch.rotation === null) delete updated.rotation;
        else updated.rotation = op.patch.rotation;
      }
      if (op.patch.wrap !== undefined) {
        if (op.patch.wrap === null) delete updated.wrap;
        else updated.wrap = op.patch.wrap;
      }
      if (op.patch.anchor !== undefined) {
        if (op.patch.anchor === null) delete updated.anchor;
        else updated.anchor = op.patch.anchor;
      }
      if (op.patch.text !== undefined) {
        if (op.patch.text === null) delete updated.text;
        else updated.text = op.patch.text;
      }
      return {
        doc: replaceLocatedBlock(doc, loc, updated),
        inverse: { type: "setShapeProps", blockId: op.blockId, patch: oldPatch },
        mapPosition: identity,
        dirtyBlockIds: [op.blockId],
      };
    }

    case "setEquation": {
      // Replace a display equation's MathML (the editor's Apply). Container-aware:
      // the equation may live in the body, a header/footer band, or a table cell.
      const loc = locateEquation(doc, op.blockId);
      if (!loc) throw new Error(`equation ${op.blockId} not found`);
      const old = loc.block.equation;
      const updated: EquationBlock = { ...loc.block, revision: loc.block.revision + 1, equation: op.equation };
      return {
        doc: replaceLocatedBlock(doc, loc, updated),
        inverse: { type: "setEquation", blockId: op.blockId, equation: old },
        mapPosition: identity,
        dirtyBlockIds: [op.blockId],
      };
    }

    case "setCustomBlockData": {
      // Replace a registered custom block's JSON `data` and bump its revision so
      // only this block re-lays-out. Powers "fetch from the backend → update the
      // block → re-render" (incl. a loading→ready transition). Container-aware.
      const loc = locateBlock(doc, op.blockId, "custom");
      if (!loc) throw new Error(`custom block ${op.blockId} not found`);
      const old = loc.block.data;
      const updated: CustomBlock = { ...loc.block, revision: loc.block.revision + 1, data: op.data };
      return {
        doc: replaceLocatedBlock(doc, loc, updated),
        inverse: { type: "setCustomBlockData", blockId: op.blockId, data: old },
        mapPosition: identity,
        dirtyBlockIds: [op.blockId],
      };
    }

    case "setEquationAlign": {
      const loc = locateEquation(doc, op.blockId);
      if (!loc) throw new Error(`equation ${op.blockId} not found`);
      const old = loc.block.align ?? "center";
      const updated: EquationBlock = { ...loc.block, revision: loc.block.revision + 1, align: op.align };
      return {
        doc: replaceLocatedBlock(doc, loc, updated),
        inverse: { type: "setEquationAlign", blockId: op.blockId, align: old },
        mapPosition: identity,
        dirtyBlockIds: [op.blockId],
      };
    }

    case "setEquationScale": {
      const loc = locateEquation(doc, op.blockId);
      if (!loc) throw new Error(`equation ${op.blockId} not found`);
      const old = loc.block.scale ?? 1;
      // Normalize the default away (like setTableAlign drops "left") so scale 1 is
      // never persisted — keeps the model tree clean and the unscaled-export path
      // byte-identical. The inverse restores the prior effective scale.
      const updated: EquationBlock = { ...loc.block, revision: loc.block.revision + 1 };
      if (op.scale === 1) delete updated.scale;
      else updated.scale = op.scale;
      return {
        doc: replaceLocatedBlock(doc, loc, updated),
        inverse: { type: "setEquationScale", blockId: op.blockId, scale: old },
        mapPosition: identity,
        dirtyBlockIds: [op.blockId],
      };
    }

    case "setTableColFractions": {
      const { where, bi, block } = mustTable(doc, op.blockId);
      const old = effectiveFractions(block);
      return {
        doc: replaceTable(doc, where, bi, { ...block, colFractions: op.fractions }),
        inverse: { type: "setTableColFractions", blockId: op.blockId, fractions: old },
        mapPosition: identity,
        dirtyBlockIds: [op.blockId],
      };
    }

    case "setTableWidthMode": {
      const { where, bi, block } = mustTable(doc, op.blockId);
      const old = block.widthMode;
      const next: TableBlock = { ...block };
      if (op.mode && op.mode !== "fixed") next.widthMode = op.mode;
      else delete next.widthMode;
      return {
        doc: replaceTable(doc, where, bi, next),
        inverse: { type: "setTableWidthMode", blockId: op.blockId, mode: old },
        mapPosition: identity,
        dirtyBlockIds: [op.blockId],
      };
    }

    case "setTablePreferredWidth": {
      const { where, bi, block } = mustTable(doc, op.blockId);
      const old = block.preferredWidth;
      const next: TableBlock = { ...block };
      if (op.width) next.preferredWidth = op.width;
      else delete next.preferredWidth;
      return {
        doc: replaceTable(doc, where, bi, next),
        inverse: { type: "setTablePreferredWidth", blockId: op.blockId, width: old ?? null },
        mapPosition: identity,
        dirtyBlockIds: [op.blockId],
      };
    }

    case "setTableAlign": {
      const { where, bi, block } = mustTable(doc, op.blockId);
      const old = block.align;
      const next: TableBlock = { ...block };
      if (op.align && op.align !== "left") next.align = op.align;
      else delete next.align;
      return {
        doc: replaceTable(doc, where, bi, next),
        inverse: { type: "setTableAlign", blockId: op.blockId, align: old ?? null },
        mapPosition: identity,
        dirtyBlockIds: [op.blockId],
      };
    }

    case "setTableProps": {
      // Table-LEVEL props (indent + cascade defaults). Patch keys present are
      // applied (a value sets, `null` clears); the inverse captures each touched
      // field's prior value (null = was absent) so undo restores it exactly.
      const { where, bi, block } = mustTable(doc, op.blockId);
      const keys = Object.keys(op.patch) as (keyof TablePropsPatch)[];
      const oldPatch: TablePropsPatch = {};
      const next: Record<string, unknown> = { ...block };
      const blockRec = block as unknown as Record<string, unknown>;
      const oldRec = oldPatch as Record<string, unknown>;
      for (const key of keys) {
        oldRec[key] = blockRec[key] ?? null;
        const val = op.patch[key];
        if (val === undefined || val === null) delete next[key];
        else next[key] = val;
      }
      return {
        doc: replaceTable(doc, where, bi, next as unknown as TableBlock),
        inverse: { type: "setTableProps", blockId: op.blockId, patch: oldPatch },
        mapPosition: identity,
        dirtyBlockIds: [op.blockId],
      };
    }

    case "setTableRow": {
      const { where, bi, block } = mustTable(doc, op.tableId);
      const old = block.rows[op.rowIndex];
      if (!old) throw new Error("setTableRow: no such row");
      const removedIds = new Set(old.cells.flatMap((c) => c.blocks.map((p) => p.id)));
      const rows = block.rows.slice();
      rows[op.rowIndex] = op.row;
      const fallback = firstParagraphInRows([op.row]);
      const inRow = (p: DocPosition): DocPosition => {
        if (!removedIds.has(p.blockId)) return p;
        // position survives if its paragraph still exists in the new row
        const kept = op.row.cells.some((c) => c.blocks.some((b) => b.id === p.blockId));
        return kept || !fallback ? p : { blockId: fallback.id, offset: 0 };
      };
      const texts = op.change?.texts && editTexts(innerParagraphs(old.cells.flatMap((c) => c.blocks)), op.change.texts);
      const back = rowChange(op.row, old);
      return {
        doc: replaceTable(doc, where, bi, { ...block, rows }),
        inverse: { type: "setTableRow", tableId: op.tableId, rowIndex: op.rowIndex, row: old, ...withChange(back && texts ? { ...back, texts: texts.map(({ res }) => res.inverse as TextEdit).reverse() } : back) },
        mapPosition: texts ? throughSteps([...texts.map(stepOf), inRow]) : inRow,
        dirtyBlockIds: [op.tableId],
      };
    }

    case "insertTableRow": {
      const { where, bi, block } = mustTable(doc, op.tableId);
      const rows = block.rows.slice();
      rows.splice(op.rowIndex, 0, op.row);
      return {
        doc: replaceTable(doc, where, bi, { ...block, rows }),
        // A table's only row can't be removed as such, so go back to having none.
        inverse:
          block.rows.length === 0
            ? { type: "setTableStructure", tableId: op.tableId, rows: [] }
            : { type: "removeTableRow", tableId: op.tableId, rowIndex: op.rowIndex },
        mapPosition: identity,
        dirtyBlockIds: [op.tableId],
      };
    }

    case "removeTableRow": {
      const { where, bi, block } = mustTable(doc, op.tableId);
      const removed = block.rows[op.rowIndex];
      if (!removed) throw new Error("removeTableRow: no such row");
      // Two people can each delete one of the last two rows.
      if (block.rows.length === 1) throw new Error("removeTableRow: a table needs a row");
      const rows = block.rows.slice();
      rows.splice(op.rowIndex, 1);
      const removedIds = new Set(removed.cells.flatMap((c) => c.blocks.map((p) => p.id)));
      const fallbackRow = rows[Math.min(op.rowIndex, rows.length - 1)];
      const fallback = fallbackRow ? firstParagraphInRows([fallbackRow]) : undefined;
      return {
        doc: replaceTable(doc, where, bi, { ...block, rows }),
        inverse: { type: "insertTableRow", tableId: op.tableId, rowIndex: op.rowIndex, row: removed },
        mapPosition: (p) =>
          removedIds.has(p.blockId) && fallback ? { blockId: fallback.id, offset: 0 } : p,
        dirtyBlockIds: [op.tableId],
      };
    }

    case "setRowHeight": {
      // Interactive row-drag height (w:trHeight). Mirrors the column op: replace a
      // single row's `props.height`, leaving the rest of its props untouched, and
      // invert to the prior height (null = none) for a free undo.
      const { where, bi, block } = mustTable(doc, op.tableId);
      const row = block.rows[op.rowIndex];
      if (!row) throw new Error("setRowHeight: no such row");
      const old = row.props?.height ?? null;
      const nextRow: TableRow = { ...row };
      const props: RowProps = { ...(row.props ?? {}) };
      if (op.height) props.height = op.height;
      else delete props.height;
      if (Object.keys(props).length) nextRow.props = props;
      else delete nextRow.props;
      const rows = block.rows.slice();
      rows[op.rowIndex] = nextRow;
      return {
        doc: replaceTable(doc, where, bi, { ...block, rows }),
        inverse: { type: "setRowHeight", tableId: op.tableId, rowIndex: op.rowIndex, height: old },
        mapPosition: identity,
        dirtyBlockIds: [op.tableId],
      };
    }

    case "setListDefinition": {
      const old = doc.lists?.[op.listId] ?? null;
      const lists = { ...(doc.lists ?? {}) };
      if (op.def) lists[op.listId] = op.def;
      else delete lists[op.listId];
      return {
        doc: { ...doc, lists },
        inverse: { type: "setListDefinition", listId: op.listId, def: old },
        mapPosition: identity,
        // Indents come from the definition → every paragraph in the list must
        // re-measure; their (revision,width) line-cache keys change with width.
        dirtyBlockIds: [],
      };
    }

    case "setTableStructure": {
      const { where, bi, block } = mustTable(doc, op.tableId);
      const oldIds = new Set(
        block.rows.flatMap((r) => r.cells.flatMap((c) => c.blocks.map((p) => p.id))),
      );
      const { column, row } = op.change ?? {};
      const fallback = (row && firstParagraphInRows(op.rows.slice(row.index))) ?? firstParagraphInRows(op.rows);
      const next: TableBlock = { ...block, rows: op.rows };
      if (op.colFractions) next.colFractions = op.colFractions;
      else delete next.colFractions;
      const inverse: Op = { type: "setTableStructure", tableId: op.tableId, rows: block.rows };
      if (block.colFractions) inverse.colFractions = block.colFractions;
      Object.assign(inverse, withChange(column ? { column: { ...column, back: !column.back } } : row ? { row: { ...row, back: !row.back } } : tableChange(op.rows, block.rows)));
      return {
        doc: replaceTable(doc, where, bi, next),
        inverse,
        mapPosition: (p) => {
          if (!oldIds.has(p.blockId)) return p;
          const kept = op.rows.some((r) =>
            r.cells.some((c) => c.blocks.some((b) => b.id === p.blockId)),
          );
          return kept || !fallback ? p : { blockId: fallback.id, offset: 0 };
        },
        dirtyBlockIds: [op.tableId],
      };
    }

    case "insertTableColumn": {
      const { where, bi, block } = mustTable(doc, op.tableId);
      const snapshot: Op = { type: "setTableStructure", tableId: op.tableId, rows: block.rows, change: { column: { index: op.colIndex, id: op.cells[0]?.id ?? "", back: false } } };
      if (block.colFractions) snapshot.colFractions = block.colFractions;
      // Span-aware: a merged cell covering the insertion point grows by one
      // column instead of having a new cell slotted into its middle.
      const rows = block.rows.map((row, ri) => {
        const cells: TableCell[] = [];
        let col = 0;
        let inserted = false;
        for (const cell of row.cells) {
          const span = cell.colSpan ?? 1;
          if (!inserted && op.colIndex > col && op.colIndex < col + span) {
            cells.push({ ...cell, colSpan: span + 1 });
            inserted = true;
          } else if (!inserted && op.colIndex === col) {
            cells.push(op.cells[ri] ?? missingCell(row, op.colIndex, op.cells));
            cells.push(cell);
            inserted = true;
          } else {
            cells.push(cell);
          }
          col += span;
        }
        if (!inserted) {
          cells.push(op.cells[ri] ?? missingCell(row, op.colIndex, op.cells)); // append at the right edge
        }
        return { ...row, cells };
      });
      let fractions = op.fractions;
      if (!fractions) {
        const old = effectiveFractions(block);
        const fresh = 1 / (old.length + 1);
        fractions = old.map((f) => f * (1 - fresh));
        fractions.splice(op.colIndex, 0, fresh);
      }
      return {
        doc: replaceTable(doc, where, bi, { ...block, rows, colFractions: fractions }),
        inverse: snapshot,
        mapPosition: identity,
        dirtyBlockIds: [op.tableId],
      };
    }

    case "setStylesheet": {
      const old = doc.stylesheet ?? { styles: [], defaultStyleId: "Normal" };
      return {
        doc: { ...doc, stylesheet: op.stylesheet },
        inverse: { type: "setStylesheet", stylesheet: old },
        mapPosition: identity,
        dirtyBlockIds: [], // restyling paragraphs happens via setRuns/setParaStyle ops
      };
    }

    case "setStyle":
    case "setDefaultStyle":
      return { ...applyStyleOp(doc, op), mapPosition: identity, dirtyBlockIds: [] }; // as setStylesheet

    case "setTableStyleSheet": {
      const old = doc.tableStyles ?? {};
      return {
        doc: { ...doc, tableStyles: op.tableStyles },
        inverse: { type: "setTableStyleSheet", tableStyles: old },
        mapPosition: identity,
        dirtyBlockIds: [], // re-baking cells happens via the table-replace ops
      };
    }

    case "setTableStyleRef": {
      const { where, bi, block } = mustTable(doc, op.tableId);
      const oldStyleId = block.styleId ?? null;
      const oldCond = block.condOverrides ?? null;
      const next: TableBlock = { ...block };
      if (op.styleId === null) delete next.styleId;
      else next.styleId = op.styleId;
      if (op.condOverrides !== undefined) {
        if (op.condOverrides === null) delete next.condOverrides;
        else next.condOverrides = op.condOverrides;
      }
      return {
        doc: replaceTable(doc, where, bi, next),
        inverse: { type: "setTableStyleRef", tableId: op.tableId, styleId: oldStyleId, condOverrides: oldCond },
        mapPosition: identity,
        dirtyBlockIds: [op.tableId],
      };
    }

    case "setSectionProps": {
      const s = doc.section;
      const old: SectionGeometry = {
        pageWidthPx: s.pageWidthPx,
        pageHeightPx: s.pageHeightPx,
        marginPx: { ...s.marginPx },
        columns: s.columns
          ? { ...s.columns, ...(s.columns.cols ? { cols: s.columns.cols.map((c) => ({ ...c })) } : {}) }
          : null,
        pageNumberStart: s.pageNumberStart ?? null,
        pageNumberFormat: s.pageNumberFormat ?? null,
        headerDistancePx: s.headerDistancePx ?? null,
        footerDistancePx: s.footerDistancePx ?? null,
        pageColorHex: s.pageColorHex ?? null,
        pageBorders: s.pageBorders ?? null,
        breakType: s.breakType ?? null,
        lineNumbering: s.lineNumbering ? { ...s.lineNumbering } : null,
      };
      const next = {
        ...s,
        pageWidthPx: op.geometry.pageWidthPx,
        pageHeightPx: op.geometry.pageHeightPx,
        marginPx: op.geometry.marginPx,
      };
      if (op.geometry.columns) next.columns = op.geometry.columns;
      else delete next.columns;
      if (op.geometry.pageNumberStart !== null) next.pageNumberStart = op.geometry.pageNumberStart;
      else delete next.pageNumberStart;
      if (op.geometry.pageNumberFormat) next.pageNumberFormat = op.geometry.pageNumberFormat;
      else if (op.geometry.pageNumberFormat === null) delete next.pageNumberFormat;
      if (op.geometry.headerDistancePx !== null) next.headerDistancePx = op.geometry.headerDistancePx;
      else delete next.headerDistancePx;
      if (op.geometry.footerDistancePx !== null) next.footerDistancePx = op.geometry.footerDistancePx;
      else delete next.footerDistancePx;
      if (op.geometry.pageColorHex !== null) next.pageColorHex = op.geometry.pageColorHex;
      else delete next.pageColorHex;
      if (op.geometry.pageBorders !== null) next.pageBorders = op.geometry.pageBorders;
      else delete next.pageBorders;
      if (op.geometry.breakType !== null) next.breakType = op.geometry.breakType;
      else delete next.breakType;
      if (op.geometry.lineNumbering !== null) next.lineNumbering = op.geometry.lineNumbering;
      else delete next.lineNumbering;
      return {
        doc: { ...doc, section: next },
        inverse: { type: "setSectionProps", geometry: old, changes: changesOf({ ...old }, { ...old, ...op.geometry }) },
        mapPosition: identity,
        dirtyBlockIds: [], // geometry change → full re-walk; line caches keyed by width
      };
    }

    case "setWatermark": {
      const { watermark, ...rest } = doc;
      return {
        doc: op.watermark ? { ...rest, watermark: op.watermark } : rest,
        inverse: { type: "setWatermark", watermark: watermark ?? null },
        mapPosition: identity,
        dirtyBlockIds: [],
      };
    }

    case "setFootnote": {
      const old = doc.footnotes?.[op.noteId] ?? null;
      const footnotes = { ...(doc.footnotes ?? {}) };
      if (op.paras) footnotes[op.noteId] = op.paras;
      else delete footnotes[op.noteId];
      const removedIds = new Set((old ?? []).map((p) => p.id));
      const fallback = doc.blocks.find((b) => b.kind === "paragraph");
      return {
        doc: { ...doc, footnotes },
        inverse: { type: "setFootnote", noteId: op.noteId, paras: old },
        mapPosition: (p) => {
          if (!removedIds.has(p.blockId)) return p;
          const kept = (op.paras ?? []).some((b) => b.id === p.blockId);
          return kept || !fallback ? p : { blockId: fallback.id, offset: 0 };
        },
        dirtyBlockIds: [],
      };
    }

    case "setEndnote": {
      const old = doc.endnotes?.[op.noteId] ?? null;
      const endnotes = { ...(doc.endnotes ?? {}) };
      if (op.paras) endnotes[op.noteId] = op.paras;
      else delete endnotes[op.noteId];
      const removedIds = new Set((old ?? []).map((p) => p.id));
      const fallback = doc.blocks.find((b) => b.kind === "paragraph");
      return {
        doc: { ...doc, endnotes },
        inverse: { type: "setEndnote", noteId: op.noteId, paras: old },
        mapPosition: (p) => {
          if (!removedIds.has(p.blockId)) return p;
          const kept = (op.paras ?? []).some((b) => b.id === p.blockId);
          return kept || !fallback ? p : { blockId: fallback.id, offset: 0 };
        },
        dirtyBlockIds: [],
      };
    }

    case "setSdtProps": {
      const old = doc.sdts?.[op.id] ?? null;
      const sdts = { ...(doc.sdts ?? {}) };
      if (op.props) sdts[op.id] = op.props;
      else delete sdts[op.id];
      return {
        doc: { ...doc, sdts },
        inverse: { type: "setSdtProps", id: op.id, props: old },
        mapPosition: identity,
        dirtyBlockIds: [], // run markers change via setRuns/applyStylePatch ops
      };
    }

    case "setField": {
      const old = doc.fields?.[op.id] ?? null;
      const fields = { ...(doc.fields ?? {}) };
      if (op.def) fields[op.id] = op.def;
      else delete fields[op.id];
      return {
        doc: { ...doc, fields },
        inverse: { type: "setField", id: op.id, def: old },
        mapPosition: identity,
        dirtyBlockIds: [], // run/block fieldId markers change via setRuns/insert ops
      };
    }

    case "setSource": {
      const old = own(doc.sources, op.tag) ?? null;
      if (op.lost && old) return { doc, inverse: op, mapPosition: identity, dirtyBlockIds: [] };
      const sources = op.source ? { ...doc.sources, [op.tag]: op.source } : { ...doc.sources };
      if (!op.source) delete sources[op.tag];
      const { sources: _, ...rest } = doc;
      return {
        doc: Object.keys(sources).length > 0 ? { ...rest, sources } : rest,
        inverse: { type: "setSource", tag: op.tag, source: old },
        mapPosition: identity,
        dirtyBlockIds: [], // what citations show follows at layout
      };
    }

    case "setCitationSettings": {
      const next = { ...doc };
      if (op.settings) next.citationSettings = op.settings;
      else delete next.citationSettings;
      return {
        doc: next,
        inverse: { type: "setCitationSettings", settings: doc.citationSettings ?? null },
        mapPosition: identity,
        dirtyBlockIds: [],
      };
    }

    case "setTocInstruction": {
      const old = doc.tocInstruction ?? null;
      const next = { ...doc };
      if (op.instruction !== null) next.tocInstruction = op.instruction;
      else delete next.tocInstruction;
      return {
        doc: next,
        inverse: { type: "setTocInstruction", instruction: old },
        mapPosition: identity,
        dirtyBlockIds: [], // entries are regenerated via insert/removeBlock ops in the same tx
      };
    }

    case "setTocList": {
      const { [op.tocId]: old, ...others } = doc.tocs ?? {};
      const { tocs: _, ...rest } = doc;
      const tocs = op.instruction !== null ? { ...others, [op.tocId]: { instruction: op.instruction } } : others;
      return {
        doc: Object.keys(tocs).length > 0 ? { ...rest, tocs } : rest,
        inverse: { ...op, instruction: old?.instruction ?? null },
        mapPosition: identity,
        dirtyBlockIds: [],
      };
    }

    case "setWordGoal": {
      const { wordGoal: old, ...rest } = doc;
      return {
        doc: op.words === null ? rest : { ...rest, wordGoal: op.words },
        inverse: { type: "setWordGoal", words: old ?? null },
        mapPosition: identity,
        dirtyBlockIds: [],
      };
    }

    case "setBookmark": {
      const old = doc.bookmarks?.[op.name] ?? null;
      const bookmarks = { ...(doc.bookmarks ?? {}) };
      if (op.range) bookmarks[op.name] = op.range;
      else delete bookmarks[op.name];
      return {
        doc: { ...doc, bookmarks },
        inverse: { type: "setBookmark", name: op.name, range: old },
        mapPosition: identity,
        dirtyBlockIds: [],
      };
    }

    case "setDocument": {
      // A coarse, whole-document replace — the inverse is the prior document, so it
      // undoes/redoes as one step. Used by DocumentEditor.append (merge) where a
      // granular op sequence can't express the change. Treated as LWW by transform;
      // positions can't be mapped across a wholesale swap (identity), and layout must
      // fully re-derive (no dirty subset).
      return {
        doc: op.doc,
        inverse: { type: "setDocument", doc },
        mapPosition: identity,
        dirtyBlockIds: [],
      };
    }

    case "setSectionBand": {
      const old = doc.section[op.band] ?? null;
      const section = { ...doc.section };
      if (op.blocks) section[op.band] = op.blocks;
      else delete section[op.band];
      const removedIds = new Set(
        (old ?? []).filter((b) => b.kind === "paragraph").map((b) => b.id),
      );
      const fallback = doc.blocks.find((b) => b.kind === "paragraph");
      return {
        doc: { ...doc, section },
        inverse: { type: "setSectionBand", band: op.band, blocks: old },
        mapPosition: (p) => {
          if (!removedIds.has(p.blockId)) return p;
          const kept = (op.blocks ?? []).some((b) => b.id === p.blockId);
          return kept || !fallback ? p : { blockId: fallback.id, offset: 0 };
        },
        dirtyBlockIds: [],
      };
    }

    case "removeTableColumn": {
      const { where, bi, block } = mustTable(doc, op.tableId);
      // As with rows: two people can each delete one of the last two.
      if (gridColumnCount(block) === 1) throw new Error("removeTableColumn: a table needs a column");
      const snapshot: Extract<Op, { type: "setTableStructure" }> = { type: "setTableStructure", tableId: op.tableId, rows: block.rows };
      if (block.colFractions) snapshot.colFractions = block.colFractions;
      const oldFractions = effectiveFractions(block);
      const removedIds = new Set<string>();
      let gone = "";
      // Span-aware: a merged cell covering the removed column shrinks; an
      // unmerged cell at that column is dropped.
      const rows = block.rows.map((row) => {
        const cells: TableCell[] = [];
        let col = 0;
        for (const cell of row.cells) {
          const span = cell.colSpan ?? 1;
          if (op.colIndex >= col && op.colIndex < col + span) {
            if (span > 1) {
              const shrunk: TableCell = { ...cell };
              if (span - 1 > 1) shrunk.colSpan = span - 1;
              else delete shrunk.colSpan;
              cells.push(shrunk);
            } else {
              gone ||= cell.id;
              for (const p of cell.blocks) removedIds.add(p.id);
            }
          } else {
            cells.push(cell);
          }
          col += span;
        }
        return { ...row, cells };
      });
      snapshot.change = { column: { index: op.colIndex, id: gone, back: true } };
      const rest = oldFractions.filter((_, i) => i !== op.colIndex);
      const sum = rest.reduce((s, f) => s + f, 0) || 1;
      const fractions = rest.map((f) => f / sum);
      const fallback = firstParagraphInRows(rows);
      return {
        doc: replaceTable(doc, where, bi, { ...block, rows, colFractions: fractions }),
        inverse: snapshot,
        mapPosition: (p) =>
          removedIds.has(p.blockId) && fallback ? { blockId: fallback.id, offset: 0 } : p,
        dirtyBlockIds: [op.tableId],
      };
    }
  }
}
