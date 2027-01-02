// Document model -> WordprocessingML. The inverse of the importer's
// documentParser + mapToModel: each model field maps back to the w:* element the
// decoder reads, so a written file re-imports to an equal model.
//
// Runs carry FULL direct formatting (every toggle explicit on/off, font, size,
// color) so a paragraph's w:pStyle can't leak run properties back through the
// cascade on re-import. Paragraph styles ride as w:pStyle only.

import type {
  Block,
  CellBorders,
  CharStyle,
  CustomBlock,
  EquationBlock,
  FieldDef,
  ImageBlock,
  Paragraph,
  ParaStyle,
  RowProps,
  Run,
  SdtProps,
  SectionProps,
  ShapeGroup,
  ShapeBlock,
  ShapeGroupChild,
  TableBlock,
  TableBorders,
  TableCell,
  TableCondOverrides,
  TableRow,
} from "@cw/shared";
import type { TableStyle, BibliographyData, CarriedObject, CitationItem, DerivedCitations, Document, FieldSpec, ShapePreset, ShapeTextBody } from "@cw/shared";
import { bibliographyParagraphs, buildInstruction, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, effectiveSection, gridColumnCount, holdsEmptySdt, inRange, isAddinField, isBibliography, isForeignField, isFormField, isHiddenParagraph, isHostField, isPageBreakOnly, isPageStart, itemsOf, lockedForWord, normSdtPath, PAGE_NUMBER_FORMATS, parseFieldInstruction, parseFieldSpec, parseTocInstruction, PLAIN_LINK, resolveStyle, soundSection, splitMergeFields, splitRunsAt, textOfRuns, turnedBox, mathToPlainText, resolveTableStyle, withTableLines, verticalRowHeights } from "@cw/shared";
import { EXTERNAL_LINK_COLOR, PAGE_BORDER_DEFAULT_SPACE } from "../../paint/paintStyle";
import { anchorAsRead, DRAWING_NS } from "../../import/docx/anchor";
import { BEHIND_THIS, withoutPlaces } from "./noteNumber";
import { HOLDS, indentXml, listPlace, LOOSE, PIECE, PLAIN, xmlOf, LINES_READ } from "../../import/docx/carry";
import { CITED_ONLY } from "../../import/docx/sources";
import { round2, twipsToPx } from "../../import/docx/units";
import { rowPlace, sayRoom, tablePlace } from "../../import/docx/verticalRoom";
import { children, el as childOf, els, numAttr, parseXml, rootEl, type XmlNode } from "../../import/docx/xml";
import { pxToEighthPoints, pxToEmu, pxToHalfPoints, pxToTwips } from "../units";
import { EQUATION_DISPLAY_PX } from "../../layout/math/equationLayout";
import { isReviewMark, isTextMark } from "../../review/ooxml/xml";
import { borderEdgeXml, hexColor as hex } from "./mappings";
import { hasRtlChars, paragraphLevels } from "../../layout/bidi";
import { MediaManager } from "./mediaPack";
import { REL, RelManager } from "./relationships";
import { NO_INDENT, objectParagraphXml, objectSpacingXml, paraBordersXml, paraCoreXml, runPropsXml, shdClearXml, shdFillXml } from "./styleProps";
import { CARRIED_OBJECT, carriedXml, embeddedXml, gradientXml, objectXml, type PartWriter } from "./carry";
import { formEdges, formOf, type Form, type FormEdge } from "./formFields";
import { orderChildren, PPR_ORDER, SECTPR_ORDER, TBLPR_ORDER, TCPR_ORDER } from "./schemaOrder";
import { getBlockType } from "../../blockRegistry";
import { columnWidths, DEFAULT_CELL_MARGIN, sizeAsRead } from "../../import/docx/tableWidth";
import { el, escapeText, textEl, WML_NS, XML_DECL } from "./xmlWrite";
import { mathmlToOmml } from "../../mathml/toOmml";

/** A run says all of its look, also that it isn't kerned where the styles are. */
const rPrXml = (s: CharStyle, ctx: Pick<PartCtx, "kerned" | "theme">): string => {
  // Text from a document with another theme (merged in, or pasted) has its fonts by name.
  let own = s;
  if (s.carried && s.carried["theme"] !== ctx.theme) {
    const { carried: _, ...rest } = s;
    own = rest;
  }
  return runPropsXml(ctx.kerned && own.kerningMinPx === undefined ? { ...own, kerningMinPx: 0 } : own);
};

export interface ExportBookmarkMark {
  id: number;
  name?: string;
  kind: "start" | "end";
  offset: number;
  /** It starts and ends at the same place. */
  point?: boolean;
}

export interface PartCtx {
  /** How wide a picture can be in the cell it is in, unless its table is as it was read. */
  cellRoomPx?: number | undefined;
  /** Where fields of several blocks begin and end (regionEdges). */
  edges?: Map<Block, Edge[]>;
  /** w:sectPr of a section that ends inside the body. */
  sectPr?: (sectionBreak: NonNullable<ParaStyle["sectionBreak"]>) => string;
  /** The header and footer parts in force, by kind and type. */
  bandRefs?: Map<string, string>;
  /** Even pages have headers and footers of their own somewhere, and so everywhere in Word. */
  evenAndOdd?: boolean;
  /** There are endnotes, and all of them were made here. */
  ownEndnotes?: boolean;
  /** The document has a watermark, which every section's headers must hold; `even`: even
   *  pages have headers of their own. */
  watermark?: { even: boolean; notOnFirst: boolean };
  /** The compatibility mode. Before 15 a table's indent is where its text begins, and not its
   *  edge. `said`: the document says so, and isn't only read as such because it says nothing. */
  mode: { value: number; said: boolean };
  tableStyles?: Record<string, TableStyle> | undefined;
  /** The styles have text kerned (stylesKern). */
  kerned: boolean;
  /** The theme of the document that is written, see fontSchemeId. */
  theme?: string;
  /** What a paragraph begins with. */
  lead?: { blockId: string; xml: string };
  rels: RelManager;
  media: MediaManager;
  warn: (code: string, detail?: string) => void;
  sdts: Record<string, SdtProps>;
  /** Doc-wide unique ids for w:bookmarkStart fallbacks. */
  nextId: () => number;
  /** model blockId -> bookmark start/end markers anchored there (body + bands).
   *  `id` pairs a start with its end; `offset` is the UTF-16 position in the
   *  paragraph text where the marker sits. */
  bookmarksByBlock: Map<string, ExportBookmarkMark[]>;
  /** Model note id ("fn2") -> w:id. Set for the body. */
  noteIds?: ReadonlyMap<string, number>;
  /** In a note that is counted: the paragraph that its number is in. */
  numberIn?: string | undefined;
  /** The notes that aren't counted, and have no number in front of their text. */
  ownMarks?: ReadonlySet<string>;
  /** model list id -> Word-valid integer numId (shared with numbering.xml). */
  listIdMap: Map<string, number>;
  /** Doc-wide set of already-emitted w14:paraId values. paraIds must be unique per
   *  document, so a paragraph whose id was already written (a copy/paste clone)
   *  emits none. Shared across body + header/footer parts. */
  seenParaIds: Set<string>;
  /** Same, for wp14:anchorId (drawing identity) — an image cloned by copy/paste
   *  must not repeat its id. Shared across body + header/footer parts. */
  seenDrawingIds: Set<string>;
  /** Header/footer parts: {page}/{pages} run text becomes live PAGE/NUMPAGES
   *  fields (the inverse of the importer's header/footer fieldTokens mode). In the
   *  body those tokens stay literal text — symmetric with import, which only
   *  tokenizes fields in bands. */
  fieldTokens?: boolean;
  /** The paragraph that a table of contents shows while it has no entries. */
  emptyToc?: Block;
  /** Where a heading is: the cached result baked into each TOC entry's PAGEREF field, so a
   *  non-updating viewer shows correct numbers (Word recomputes on F9 regardless). */
  pageOf?: (blockId: string) => string | undefined;
  /** Ensure the heading block has an in-document bookmark (synthesizing one if the
   *  doc has none) and return its name, so a live PAGEREF can point at it. Returns
   *  undefined if the target block doesn't exist (dangling TOC entry). */
  ensureTocBookmark?: (blockId: string) => string | undefined;
  /** The document's preserved `TOC` field instruction, re-emitted verbatim (and its
   *  switches honored). Absent → a sensible default ` TOC \o "1-3" \h \z \u `. */
  tocInstruction?: string;
  /** The other lists, by the `tocId` of their entries. */
  tocs?: Record<string, { instruction: string }>;
  /** The styles of captions: what stands before one stays on its page. */
  captionStyles?: ReadonlySet<string>;
  /** Custom (non-built-in) fields keyed by id — a contiguous run of body blocks
   *  sharing a `fieldId` is re-emitted as the field's complex region (begin /
   *  instrText / separate … end), wrapping the result blocks. */
  fields?: Record<string, FieldDef>;
  /** What citations and lists of sources say. */
  citing: { doc: Document; derived: DerivedCitations };
  /** Where parts go that are only passed on. */
  parts?: PartWriter;
  /** By the id of a table, how many twips wide the place is that it stands in. */
  tableRoom?: ReadonlyMap<string, number>;
  /** By the id of a table, the room that its vertical text has. */
  verticalRoom?: ReadonlyMap<string, VerticalRoom>;
  /** The part, how many tables are written in it, and what is said of the rows that have such room: see sayRoom. */
  tables?: { part: string; count: number; rooms: string[] };
}

/** What Word is told of vertical text on our page. By itself it would give a row the height of one
 *  line, and a column that fits its contents the width of one, and cut off the rest. In px. */
export interface VerticalRoom {
  /** Of the rows that the text makes higher. */
  heights: number[];
  /** Of the cells with several lines, by row and column ("0,2"): `share` is that of the table's width. */
  widths: Map<string, { px: number; share: number }>;
}

// ---------------------------------------------------------------------------
// Runs

/** w:t / w:tab content for a run's text. */
function runContent(text: string): string {
  if (text.length === 0) return "";
  let out = "";
  for (const piece of text.split(/([\t\v])/)) {
    if (piece === "\t") out += el("w:tab");
    else if (piece === "\v") out += el("w:br"); // Shift+Enter
    else if (piece.length > 0) out += textEl(piece);
  }
  return out;
}

// Page-number tokens the layout substitutes per page ({page}, {page:roman}, …,
// {pages}). On export they become live PAGE/NUMPAGES fields — the inverse of the
// importer's fieldToken (documentParser.ts) — so a re-rendered footer shows the real
// page number instead of literal "{page}" text.
const PAGE_TOKEN_RE = /\{(page(?::(?:arabic|roman|Roman|alpha|Alpha))?|pages|sectionpages)\}/g;
const PAGE_TOKEN_TEST = /\{(?:page(?::(?:arabic|roman|Roman|alpha|Alpha))?|pages|sectionpages)\}/;

/** OOXML field instruction for a page-number token. */
function fieldInstr(token: string): string {
  if (token === "pages") return " NUMPAGES \\* MERGEFORMAT ";
  if (token === "sectionpages") return " SECTIONPAGES \\* MERGEFORMAT ";
  const fmt = token.includes(":") ? token.slice(token.indexOf(":") + 1) : undefined;
  const sw =
    fmt === "roman" ? " \\* roman"
    : fmt === "Roman" ? " \\* ROMAN"
    : fmt === "alpha" ? " \\* alphabetic"
    : fmt === "Alpha" ? " \\* ALPHABETIC"
    : fmt === "arabic" ? " \\* Arabic"
    : "";
  return ` PAGE${sw} \\* MERGEFORMAT `;
}

/** Serialize a run's text, emitting each page-number token as a field in the run's
 *  format and the literal segments around it as plain runs. The field has no cached
 *  result — Word recomputes it, in the format of the marks, and re-import reads
 *  the instruction, not the result. */
function runBodyWithFields(text: string, rPr: string): string {
  let out = "";
  let last = 0;
  PAGE_TOKEN_RE.lastIndex = 0;
  let m: RegExpExecArray | null;
  while ((m = PAGE_TOKEN_RE.exec(text)) !== null) {
    if (m.index > last) out += el("w:r", undefined, rPr + runContent(text.slice(last, m.index)));
    out += marksLike(rPr, fldRun("begin") + instrRun(fieldInstr(m[1]!)) + fldRun("separate") + fldRun("end"));
    last = m.index + m[0].length;
  }
  if (last < text.length) out += el("w:r", undefined, rPr + runContent(text.slice(last)));
  return out;
}

/** Around what is in a link. An anchor (#name) is in the document; otherwise it is an external rel. */
const linkXml = (link: string, inner: string, ctx: PartCtx): string =>
  el("w:hyperlink", link.startsWith("#") ? { "w:anchor": link.slice(1) } : { "r:id": ctx.rels.add(REL.hyperlink, link, true) }, inner);

/** `within` the w:hyperlink of its link already. */
function singleRun(run: Run, ctx: PartCtx, within = false): string {
  const edge = EDGES.get(run);
  if (edge !== undefined) return edge;
  const s = run.style;
  const embedded = s.equation?.object;
  if (embedded) {
    const xml = ctx.parts && embeddedXml(ctx.sdts[embedded.objectRef]?.object, ctx);
    const { equation: _, ...look } = s;
    if (xml) return el("w:r", undefined, rPrXml(embedded.raisePx ? { ...look, positionPx: embedded.raisePx } : look, ctx) + xml);
    ctx.warn("object-dropped", mathToPlainText(s.equation!.root));
  }
  // Inline equation: the run is a single U+FFFC carrying MathML; emit inline OMML
  // (m:oMath, a valid sibling of w:r in the paragraph) instead of a text run. A
  // hyperlinked equation keeps its w:hyperlink wrapper (the importer reads math
  // under w:hyperlink) so the link survives a round-trip.
  if (s.equation) {
    const oMath = mathmlToOmml({ root: s.equation.root, display: false }, equationLook(s.fontSizePx));
    return s.link && !within ? linkXml(s.link, oMath, ctx) : oMath;
  }
  // A link is blue and underlined here, whatever its text looks like.
  const isLink = s.link !== undefined && !s.link.startsWith("#") && !s.underline && s.carried?.[PLAIN_LINK] === undefined;
  const rPr = rPrXml(isLink ? { ...s, color: EXTERNAL_LINK_COLOR, underline: true } : s, ctx);
  const place = s.noteMark && ctx.numberIn !== undefined ? BEHIND_THIS : "";
  const sym = (): string => el("w:sym", { "w:font": s.symbol!.font, "w:char": s.symbol!.char }).repeat([...run.text].length);
  // A mark whose note is gone is left out: Word calls a file with one damaged.
  if (s.footnoteRef ?? s.endnoteRef) {
    const docxId = ctx.noteIds?.get((s.footnoteRef ?? s.endnoteRef)!);
    const ref = s.footnoteRef ? "w:footnoteReference" : "w:endnoteReference";
    if (docxId === undefined) return "";
    return el("w:r", undefined, rPr + (s.noteMark ? el(ref, { "w:customMarkFollows": "1", "w:id": docxId }) + (s.symbol ? sym() : runContent(run.text)) : el(ref, { "w:id": docxId })));
  }
  if (s.symbol) {
    // Symbol-font glyph: re-emit w:sym (font + hex code point) instead of w:t, so
    // it round-trips as a real Word symbol rather than a stray Private-Use char.
    // The same symbol several times in a row is one run.
    return el("w:r", undefined, rPr + sym()) + place;
  }
  // Page-number tokens -> live PAGE/NUMPAGES fields (header/footer only). Skipped
  // inside hyperlinks (page tokens never live in a link) so the wrapper logic
  // below stays simple.
  if (ctx.fieldTokens && !s.link && PAGE_TOKEN_TEST.test(run.text)) {
    return runBodyWithFields(run.text, rPr);
  }
  const r = el("w:r", undefined, rPr + runContent(run.text)) + place;
  return s.link && !within ? linkXml(s.link, r, ctx) : r;
}

/** Serialize a run list, reconstructing NESTED inline content controls from each
 *  run's `sdtPath` (outer→inner) via longest-common-prefix grouping: runs sharing
 *  the id at `depth` are wrapped in one w:sdt and recursed at depth+1; runs with
 *  no control at this depth flush to `fieldRunsXml` (built-in field grouping, the
 *  innermost layer). */
function runsXml(runs: Run[], ctx: PartCtx): string {
  return nestRunSdt(runs, 0, ctx);
}

function nestRunSdt(runs: Run[], depth: number, ctx: PartCtx): string {
  let out = "";
  let i = 0;
  while (i < runs.length) {
    const path = runs[i]!.style.sdtPath;
    if (!path || path.length <= depth) {
      const seg: Run[] = [];
      while (i < runs.length && (runs[i]!.style.sdtPath?.length ?? 0) <= depth) seg.push(runs[i++]!);
      out += fieldRunsXml(seg, ctx);
    } else {
      const id = path[depth]!;
      const seg: Run[] = [];
      while (i < runs.length && runs[i]!.style.sdtPath?.[depth] === id) seg.push(runs[i++]!);
      const empty = seg.length === 1 && path.length === depth + 1 && holdsEmptySdt(seg[0]!.text, seg[0]!.style) && !ctx.fields?.[seg[0]!.style.fieldId ?? ""]; // an index entry says nothing here
      const inner = empty ? "" : nestRunSdt(seg, depth + 1, ctx);
      // The number of a note goes behind a control for text, if nothing in it comes after the number.
      const number = inner.includes(BEHIND_THIS);
      const behind = number && holdsOnlyText(ctx.sdts[id]) && seg.every((r) => r.style.noteMark || r.text === "");
      out += controlXml(ctx.sdts[id], behind ? withoutPlaces(inner) : inner, ctx, number && !behind) + (behind ? BEHIND_THIS : "");
    }
  }
  return out;
}

/** The instruction of a field as it is written. */
export function instructionOf({ spec, instruction }: FieldDef): string {
  // An older version of the editor, asked to update a field, leaves out what it shows.
  if (spec?.type === "REF" && spec.show && !/\\[nrwp]\b/i.test(instruction)) instruction = buildInstruction(spec);
  // Updating, Word takes the size and the colour along from the caption or heading, whose
  // runs have them here. With this switch it goes by the first letter of the instruction.
  const styled = spec?.type === "REF" || (spec?.type === "STYLEREF" && !spec.number);
  return styled && !instruction.includes("\\*") ? `${instruction.trimEnd()} \\* CHARFORMAT ` : instruction;
}

/** Group runs sharing a built-in field's id into a complex field
 *  (begin/instrText/separate/result/end). PAGE/NUMPAGES emit an EMPTY cached
 *  result (their run text is our internal {page} token — Word recomputes; on
 *  re-import we re-materialize the token); DATE/TIME/IF emit the materialized
 *  result text. Untagged runs pass through as plain runs. */
function fieldRunsXml(runs: Run[], ctx: PartCtx): string {
  let out = "";
  let i = 0;
  while (i < runs.length) {
    const fid = runs[i]!.style.fieldId;
    const def = fid ? ctx.fields?.[fid] : undefined;
    if (fid && def && def.kind === "builtin") {
      let j = i;
      const seg: Run[] = [];
      while (j < runs.length && runs[j]!.style.fieldId === fid) seg.push(runs[j++]!);
      if (def.spec?.type === "CITATION") {
        out += citationXml(def, def.spec, seg, ctx);
        i = j;
        continue;
      }
      const empty = !def.spec && seg.length === 1 && seg[0]!.text === " " && !!seg[0]!.style.hidden; // see closeKept
      const isToken = empty || def.spec?.type === "PAGE" || def.spec?.type === "NUMPAGES" || (!!ctx.fieldTokens && seg.some((r) => PAGE_TOKEN_TEST.test(r.text)));
      // By its first word it may not look like one: what is in it isn't to be written as a field then, either.
      const foreign = isForeignField(def) || isAddinField(def);
      const kept = !isToken && !def.spec;
      // All of a field can be in a link. Within the field, Word would write over it.
      const { link } = seg[0]!.style;
      const linked = kept && !foreign && link !== undefined && seg.every((r) => EDGES.has(r) || r.style.link === link) ? link : undefined;
      const result = seg.map((r) => (kept ? singleRun(r, ctx, linked !== undefined) : el("w:r", undefined, rPrXml(r.style, ctx) + (isToken ? "" : runContent(r.text))))).join("");
      const { spec } = def;
      const instruction = instructionOf(def);
      // What Word itself works out from the instruction has no result in the file.
      const bare = empty || /^\s*MACROBUTTON\b/i.test(instruction);
      const begin = foreign ? beginXml(def, ctx) : fldRun("begin", isLockedField(def, ctx)) + (!spec ? nestedXml(instruction) : instrXml(instruction)) + (bare ? "" : fldRun("separate"));
      // Only the blank in its place is hidden. Hidden itself, an entry isn't in Word's index, nor is an old equation seen.
      const whole = marksLike(rPrXml(empty && !foreign ? shown(seg[0]!.style) : seg[0]!.style, ctx), begin + (bare ? "" : result) + fldRun("end"));
      out += linked === undefined ? whole : linkXml(linked, whole, ctx);
      i = j;
    } else {
      out += singleRun(runs[i]!, ctx);
      i++;
    }
  }
  return out;
}

/** A content control of Word's own kind, which has an id and says what it is. */
function wordControl(kind: "w:citation" | "w:bibliography", content: string, ctx: PartCtx, tag?: string): string {
  let id = "";
  do id = el("w:id", { "w:val": 700_000_000 + ctx.nextId() });
  while (ctx.seenDrawingIds.has(id));
  ctx.seenDrawingIds.add(id);
  return el("w:sdt", undefined, el("w:sdtPr", undefined, (tag ? el("w:tag", { "w:val": tag }) : "") + id + el(kind)) + el("w:sdtContent", undefined, content));
}

/** The beginning of a field that Word is to leave as it is, where it can't make the same. */
const citingBegin = (locked: boolean | undefined, ctx: PartCtx): string => fldRun("begin", locked || lockedForWord(ctx.citing.doc.citationSettings));
/** One that is only kept: a list with more in its last paragraph isn't a block of ours. */
const isLockedField = (def: FieldDef, ctx: PartCtx): boolean =>
  !!def.locked || (/^\s*BIBLIOGRAPHY\b/i.test(def.instruction) && lockedForWord(ctx.citing.doc.citationSettings));

/** A citation as Word has it: a field in a control, with what it says now as its result. */
function citationXml(def: FieldDef, spec: Extract<FieldSpec, { type: "CITATION" }>, kept: Run[], ctx: PartCtx): string {
  const result = kept.map((r) => el("w:r", undefined, rPrXml(r.style, ctx) + runContent(r.text))).join("");
  const cited = itemsOf(spec);
  // What a file said is kept for as long as it cites the same.
  const was = parseFieldSpec(parseFieldInstruction(def.instruction), kept[0]!.style);
  const said = (items: readonly CitationItem[]): string => JSON.stringify(items.map((it) => Object.entries(it).filter(([, v]) => v !== undefined).sort(([a], [b]) => (a < b ? -1 : 1))));
  const same = was?.type === "CITATION" && said(was.items) === said(cited) && def.instruction !== buildInstruction(spec);
  // Without the author Word puts the title there, unless told not to. MLA has only the title then.
  const mla = ctx.citing.derived.style === "mla";
  const items = cited.map((it) => (it.suppressAuthor ? { ...it, suppressTitle: !mla || !!it.locator } : it));
  const instruction = same ? def.instruction : buildInstruction({ ...spec, items });
  return wordControl("w:citation", marksLike(rPrXml(kept[0]!.style, ctx), citingBegin(def.locked, ctx) + instrRun(instruction) + fldRun("separate") + result + fldRun("end")), ctx);
}

/** The list of sources, likewise. */
function bibliographyXml(block: CustomBlock, ctx: PartCtx): string {
  const { doc, derived } = ctx.citing;
  const paragraphs = bibliographyParagraphs(doc, block, derived);
  const entries = paragraphs.map((p) => paragraphXml(p, ctx));
  const like = (p: Paragraph | undefined, xml: string): string => marksLike(p?.runs[0] ? rPrXml(p.runs[0].style, ctx) : "", xml);
  const lcid = derived.language?.startsWith("uk") ? " \\l 1058 " : "";
  const data = block.data as BibliographyData | undefined;
  entries[0] = injectAfterPPr(entries[0]!, like(paragraphs[0], citingBegin(data?.locked, ctx) + instrRun(` BIBLIOGRAPHY ${lcid}`) + fldRun("separate")));
  entries.push(injectBeforePClose(entries.pop()!, like(paragraphs.at(-1), fldRun("end"))));
  return wordControl("w:bibliography", entries.join(""), ctx, data?.all ? undefined : CITED_ONLY);
}

export const CONTROL_OPENED = ["control-as-rich-text", "Content controls that hold more than Word allows in their kind, such as several paragraphs in one for plain text, were written as rich text."] as const;

/** Whether it can hold only text, see `controlXml`. */
export const holdsOnlyText = (props: SdtProps | undefined): boolean => !!props && (props.type !== "richText" || !!props.carried?.["w:dataBinding"]) && !props.placeholder;

/** Whether a bookmark ends behind some of the text of `content`, wherever it began. One that only
 *  starts there, or ends before all the text, is fine (measured in Word). Those of _cwrev: are ours
 *  alone: they stand for changes, and go again. */
function endsBookmarkBehindText(content: string): boolean {
  const text = content.search(/<w:r[ >/]/);
  if (text < 0) return false;
  const standIns = new Set([...content.matchAll(/<w:bookmarkStart w:id="(\d+)" w:name="_cwrev\d*:/g)].map((m) => m[1]));
  return [...content.slice(text).matchAll(/<w:bookmarkEnd w:id="(\d+)"/g)].some((m) => !standIns.has(m[1]));
}

/** Word doesn't open a file in which a control for a line of text, a choice, a date or a box to
 *  tick, or one bound to data, holds more than that (measured in Word, as is what counts as more).
 *  Such a control is written as one for any content, also when the number of a note comes into it
 *  (`number`). While it shows its placeholder it may hold anything. */
function controlXml(props: SdtProps | undefined, content: string, ctx: PartCtx, number: boolean): string {
  if (props && holdsOnlyText(props)) {
    const more = props.type === "checkbox" ? /<w:(?:sdt|drawing|pict|object|footnoteReference|endnoteReference)\b/ : /<w:(?:sdt|drawing|pict|object|footnoteReference|endnoteReference|hyperlink|fldSimple|fldChar|sym|ptab)\b|<m:oMath/;
    if (number || more.test(content) || endsBookmarkBehindText(content) || (content.match(/<w:p[ >/]/g)?.length ?? 0) > 1) {
      const { "w:dataBinding": _, ...carried } = props.carried ?? {};
      props = { ...props, type: "richText", carried };
      ctx.warn(...CONTROL_OPENED);
    }
  }
  return el("w:sdt", undefined, sdtPrXml(props, ctx) + el("w:sdtContent", undefined, content));
}

function sdtPrXml(props: SdtProps | undefined, ctx: PartCtx): string {
  if (!props) return el("w:sdtPr");
  const c: string[] = [];
  if (props.alias) c.push(el("w:alias", { "w:val": props.alias }));
  if (props.tag) c.push(el("w:tag", { "w:val": props.tag }));
  // Its id has to be unique, also after the control was copied.
  const kept = carriedXml(props.carried, "sdtPr").filter((x) => !x.startsWith("<w:id") || (!ctx.seenDrawingIds.has(x) && !!ctx.seenDrawingIds.add(x)));
  c.push(...kept.filter((x) => x.startsWith("<w:id")));
  // w:lock is a metadata child and MUST precede the control-type element (w:text,
  // w:dropDownList, w:date, w14:checkbox, …), which is the final child of CT_SdtPr.
  // Word rejects a lock that follows the type element (issue #180).
  if (props.lockContent || props.lockControl) {
    const v =
      props.lockContent && props.lockControl ? "sdtContentLocked"
      : props.lockContent ? "contentLocked"
      : "sdtLocked";
    c.push(el("w:lock", { "w:val": v }));
  }
  // Version 0.13 didn't know it yet, and stored it with what it carries.
  const { "w:temporary": stored } = props.carried ?? {};
  if (props.temporary ?? (typeof stored === "string" && !/w:val="(?:0|false|off)"/.test(stored))) c.push(el("w:temporary"));
  if (props.placeholder) c.push(el("w:showingPlcHdr"));
  c.push(...kept.filter((x) => !x.startsWith("<w:id")));
  if (props.type === "plainText") c.push(el("w:text"));
  else if (props.type === "dropDown" || props.type === "comboBox") {
    const items = (props.listItems ?? [])
      .map((it) => el("w:listItem", { "w:displayText": it.display, "w:value": it.value }))
      .join("");
    c.push(el(props.type === "dropDown" ? "w:dropDownList" : "w:comboBox", undefined, items));
  } else if (props.type === "date") {
    c.push(el("w:date", undefined, props.dateFormat ? el("w:dateFormat", { "w:val": props.dateFormat }) : ""));
  } else if (props.type === "checkbox") {
    const box = [el("w14:checked", { "w14:val": props.checked ? "1" : "0" })];
    if (props.checkedSymbol) box.push(el("w14:checkedState", { "w14:font": props.checkedSymbol.font, "w14:val": props.checkedSymbol.val }));
    if (props.uncheckedSymbol) box.push(el("w14:uncheckedState", { "w14:font": props.uncheckedSymbol.font, "w14:val": props.uncheckedSymbol.val }));
    c.push(el("w14:checkbox", undefined, box.join("")));
  }
  return el("w:sdtPr", undefined, c.join(""));
}

// ---------------------------------------------------------------------------
// Paragraphs

/** What a paragraph gets from its style. */
function byStyle(style: ParaStyle, ctx: PartCtx): Partial<ParaStyle> | undefined {
  const sheet = ctx.citing.doc.stylesheet;
  return sheet && resolveStyle(sheet, style.namedStyle ?? sheet.defaultStyleId).para;
}

/** The indents, if one that the paragraph's style has isn't there: Word has to be told. */
function noIndentXml(style: ParaStyle, ctx: PartCtx): string | undefined {
  const named = byStyle(style, ctx);
  if (!named || style.list || (["indentLeftPx", "indentRightPx", "indentFirstLinePx"] as const).every((k) => style[k] || !named[k])) return undefined;
  return indentXml({ indentLeftPx: style.indentLeftPx, indentRightPx: style.indentRightPx ?? 0, indentFirstLinePx: style.indentFirstLinePx });
}

/** The w:ind of a paragraph in a list, which counts instead of that of the level: here it is on
 *  top of it. Undefined if it has none of its own. */
function listIndentXml(style: ParaStyle, ctx: PartCtx): string | undefined {
  const levels = style.list && ctx.citing.doc.lists?.[style.list.listId]?.levels;
  const level = levels?.[Math.min(style.list!.level, levels.length - 1)];
  if (!level) return undefined;
  const right = style.indentRightPx ?? 0;
  if (style.carried?.["w:numPr"] === listPlace(style.list!)) {
    const [xml] = carriedXml(style.carried, "listIndent");
    const ind = xml ? rootEl(parseXml(xml, "document.xml"), "w:ind") : undefined;
    const px = (name: string): number => round2(twipsToPx(numAttr(ind, name) ?? 0));
    if (ind && Math.max(0, round2(px("w:left") - level.indentLeftPx)) === style.indentLeftPx && px("w:right") === round2(right)) return xml;
  }
  return style.indentLeftPx ? el("w:ind", { "w:left": pxToTwips(level.indentLeftPx + style.indentLeftPx), ...(right ? { "w:right": pxToTwips(right) } : {}) }) : undefined;
}

const NO_NEW_PAGE = el("w:pageBreakBefore", { "w:val": "0" });

function pPrXml(style: ParaStyle, ctx: PartCtx, markRun?: CharStyle, breakOnly = false): string {
  const c: string[] = [];
  if (style.namedStyle) c.push(el("w:pStyle", { "w:val": style.namedStyle }));
  if (style.list) {
    const numId = ctx.listIdMap.get(style.list.listId) ?? 0;
    c.push(el("w:numPr", undefined, el("w:ilvl", { "w:val": style.list.level }) + el("w:numId", { "w:val": numId })));
  } else if (style.listCleared) {
    // Explicit "remove numbering" (issue #152) — numId=0 overrides a list the
    // paragraph's named style would otherwise provide, so the opt-out round-trips.
    c.push(el("w:numPr", undefined, el("w:numId", { "w:val": 0 })));
  }
  if (style.pageBreakBefore && !breakOnly) c.push(el("w:pageBreakBefore"));
  else if (!style.pageBreakBefore && byStyle(style, ctx)?.pageBreakBefore) c.push(NO_NEW_PAGE); // its style would begin a page
  const next = style.keepWithNext && !String(style.carried?.[LOOSE] ?? "").includes("next");
  if (style.keepWithNext !== undefined) c.push(el("w:keepNext", next ? undefined : { "w:val": "0" }));
  if (style.keepLinesTogether !== undefined) c.push(el("w:keepLines", style.keepLinesTogether ? undefined : { "w:val": "0" }));
  // Minor paragraph props (issue #62). Each on/off element is emitted whenever the
  // field is DEFINED (an explicit "0" preserves an OFF that overrides a true value
  // inherited from style.namedStyle); absent stays absent. w:textAlignment is the
  // sole valued element. Our importer is order-independent, so grouping here is fine.
  if (style.widowControl !== undefined) c.push(el("w:widowControl", style.widowControl ? undefined : { "w:val": "0" }));
  if (style.suppressLineNumbers !== undefined) c.push(el("w:suppressLineNumbers", style.suppressLineNumbers ? undefined : { "w:val": "0" }));
  if (style.mirrorIndents !== undefined) c.push(el("w:mirrorIndents", style.mirrorIndents ? undefined : { "w:val": "0" }));
  if (style.adjustRightInd !== undefined) c.push(el("w:adjustRightInd", style.adjustRightInd ? undefined : { "w:val": "0" }));
  // Unmodeled low-frequency CJK / hyphenation toggles (issue #161) — round-trip-only,
  // same DEFINED-emits-explicit-on/off encoding as the issue-#62 minor props above.
  if (style.snapToGrid !== undefined) c.push(el("w:snapToGrid", style.snapToGrid ? undefined : { "w:val": "0" }));
  if (style.suppressAutoHyphens !== undefined) c.push(el("w:suppressAutoHyphens", style.suppressAutoHyphens ? undefined : { "w:val": "0" }));
  if (style.kinsoku !== undefined) c.push(el("w:kinsoku", style.kinsoku ? undefined : { "w:val": "0" }));
  if (style.overflowPunct !== undefined) c.push(el("w:overflowPunct", style.overflowPunct ? undefined : { "w:val": "0" }));
  if (style.wordWrap !== undefined) c.push(el("w:wordWrap", style.wordWrap ? undefined : { "w:val": "0" }));
  if (style.topLinePunct !== undefined) c.push(el("w:topLinePunct", style.topLinePunct ? undefined : { "w:val": "0" }));
  if (style.autoSpaceDE !== undefined) c.push(el("w:autoSpaceDE", style.autoSpaceDE ? undefined : { "w:val": "0" }));
  if (style.autoSpaceDN !== undefined) c.push(el("w:autoSpaceDN", style.autoSpaceDN ? undefined : { "w:val": "0" }));
  if (style.textAlignment) c.push(el("w:textAlignment", { "w:val": style.textAlignment }));
  if (style.outlineLevel !== undefined) c.push(el("w:outlineLvl", { "w:val": style.outlineLevel }));
  // w:pBdr / w:shd precede spacing/ind/jc in the CT_PPr schema sequence.
  // Real edges win; else an explicit clear (issue #153) re-emits an empty w:pBdr so a
  // "no box" over a bordered named style survives the round-trip.
  if (style.borders) c.push(paraBordersXml(style.borders));
  else if (style.bordersCleared) c.push(el("w:pBdr"));
  // A concrete fill wins; else an explicit clear (issue #147) re-emits the empty
  // w:shd so a "No Color" over a shaded named style survives the round-trip.
  if (style.shading) c.push(shdFillXml(style.shading));
  else if (style.shadingCleared) c.push(shdClearXml());

  // bidi / spacing / indent / contextualSpacing / jc / tabs — shared with the TOC
  // generator. paraCoreXml owns w:bidi (do NOT re-emit it here or the pPr would
  // carry two of them). Its elements are spread in so the whole pPr sorts as one list.
  const indent = listIndentXml(style, ctx) ?? noIndentXml(style, ctx);
  const [spread] = style.align === "justify" ? carriedXml(style.carried, "spread") : [];
  c.push(...paraCoreXml(style).filter((x) => !(indent && x.startsWith("<w:ind ")) && !(spread && x.startsWith("<w:jc "))), ...(indent ? [indent] : []), ...(spread ? [spread] : []));

  // The paragraph mark's run props size empty lines on re-import.
  if (markRun) c.push(rPrXml(markRun, ctx));

  c.push(...carriedXml(style.carried, "pPr").filter((x) => !markRun || !x.startsWith("<w:rPr")));

  // A mid-document section break rides the paragraph that ENDS the section.
  if (style.sectionBreak && ctx.sectPr) c.push(ctx.sectPr(style.sectionBreak));

  // Word enforces CT_PPr's xsd:sequence — the pushes above are in a convenient
  // (grouped) order; sort to the schema order before emitting (issue #180).
  return el("w:pPr", undefined, orderChildren(c, PPR_ORDER).join(""));
}

const bookmarkEl = (m: ExportBookmarkMark): string =>
  m.kind === "start"
    ? el("w:bookmarkStart", { "w:id": m.id, "w:name": m.name ?? "" })
    : el("w:bookmarkEnd", { "w:id": m.id });

const COLUMN_BREAK = el("w:r", undefined, el("w:br", { "w:type": "column" }));
const PAGE_BREAK = el("w:r", undefined, el("w:br", { "w:type": "page" }));

/** The mark of a paragraph whose text is hidden is hidden too, or Word gives it a line. */
const markRunOf = (p: Paragraph): CharStyle | undefined => (isEmptyParagraph(p) || (isHiddenParagraph(p) && !p.style.markShown)) && p.runs[0] ? p.runs[0].style : undefined;

const isEmptyParagraph = (p: Paragraph): boolean => p.runs.every((r) => r.text.length === 0) && !p.runs.some((r) => r.style.footnoteRef);

/** Word orders Hebrew and Arabic by w:rtl on their runs, which our editor doesn't set: what was typed
 *  is divided where the direction changes, and marked, so that Word shows the order seen here. A run
 *  that says, as those of a Word file do (see mapRun), is left as it is. */
function withDirections(p: Paragraph, ctx: PartCtx): Run[] {
  const typed = (r: Run): boolean => r.style.rtl === undefined && !r.style.fieldId && !r.style.equation && !r.style.footnoteRef && !r.style.endnoteRef;
  if (!p.runs.some((r) => typed(r) && hasRtlChars(r.text))) return p.runs;
  // A {page} to be saved as a field is read as the number that it stands for, and stays in one piece.
  const read = ctx.fieldTokens ? p.runs.map((r) => ({ ...r, text: r.text.replace(PAGE_TOKEN_RE, (token) => "1".repeat(token.length)) })) : p.runs;
  const levels = paragraphLevels({ ...p, runs: read });
  if (!levels) return p.runs;
  const marks = marksFor(read.map((r) => r.text).join(""), levels);
  let at = 0;
  return p.runs.flatMap((r) => {
    const start = at;
    at += r.text.length;
    if (!typed(r) || r.text === "") return [r];
    const out: Run[] = [];
    for (let from = 0, i = 1; i <= r.text.length; i++) {
      if (i < r.text.length && marks[start + i] === marks[start + from]) continue;
      const mark = marks[start + from];
      let style = r.style;
      if (mark) style = { ...style, rtl: true };
      if (mark === "date") style.lang = { ...style.lang, bidi: "he-IL" };
      out.push({ text: r.text.slice(from, i), style });
      from = i;
    }
    return out;
  });
}

/** Which characters Word is to order from the right: those at an odd level, and numbers among them,
 *  which are at a level above without Latin letters. Word puts a number that isn't marked elsewhere.
 *  A date or a fraction marked so is turned round (28/8 to 8/28) unless its language is Hebrew, whatever
 *  is around it and even beside Arabic. Its run holds digits and slashes only, so no word is misread. */
function marksFor(text: string, levels: Int8Array): ("rtl" | "date" | undefined)[] {
  const marks = Array.from(levels, (level): "rtl" | "date" | undefined => (level % 2 === 1 ? "rtl" : undefined));
  for (let from = 0; from < levels.length; from++) {
    if (levels[from] === 0 || levels[from]! % 2 === 1) continue;
    let to = from;
    while (to < levels.length && levels[to] === levels[from]) to++;
    if (!/\p{Script=Latin}|\p{Script=Greek}|\p{Script=Cyrillic}/u.test(text.slice(from, to))) marks.fill("rtl", from, to);
    from = to - 1;
  }
  for (const found of text.matchAll(/\p{Nd}+(?:\/\p{Nd}+)+/gu)) {
    if (marks[found.index]) marks.fill("date", found.index, found.index + found[0].length);
  }
  return marks;
}

function paragraphXml(p: Paragraph, ctx: PartCtx): string {
  const isEmpty = isEmptyParagraph(p);
  const breakOnly = isEmpty && isPageBreakOnly(p);
  const pPr = pPrXml(p.style, ctx, markRunOf(p), breakOnly) + (breakOnly ? PAGE_BREAK : "") + (ctx.lead?.blockId === p.id ? ctx.lead.xml : "") + (p.style.columnBreakBefore ? COLUMN_BREAK : "");
  const directed = isEmpty ? [] : withDirections({ ...p, runs: withoutForms(p.runs, ctx) }, ctx);
  const runs = withEdges(directed, ctx.edges?.get(p), ctx);
  const marks = ctx.bookmarksByBlock.get(p.id);
  const pAttrs = paraIdAttrs(p, ctx);

  if (!marks || marks.length === 0) {
    return el("w:p", pAttrs, pPr + runsXml(runs, ctx));
  }
  return el("w:p", pAttrs, pPr + runsXml(withBookmarks(runs, marks, ctx), ctx));
}

/** The control that holds only text and goes on across this place: nothing but text can begin or end there. */
export function textControlAt(runs: readonly Run[], offset: number, sdts: Record<string, SdtProps>): { from: number; to: number } | undefined {
  let [id, from, at]: [string | undefined, number, number] = [undefined, 0, 0];
  for (const r of runs) {
    const own = r.style.sdtPath?.find((x) => holdsOnlyText(sdts[x]));
    if (own !== id) {
      if (at >= offset) break;
      [id, from] = [own, at];
    }
    at += r.text.length;
  }
  return id && from < offset && offset < at ? { from, to: at } : undefined;
}

/** The runs with each page number apart from the text around it, in which a bookmark can begin and end. */
function tokensApart(runs: Run[], ctx: PartCtx): Run[] {
  if (!ctx.fieldTokens) return runs;
  return runs.flatMap((run) => {
    if (EDGES.has(run) || run.style.fieldId || !PAGE_TOKEN_TEST.test(run.text)) return [run];
    const tokens = [...run.text.matchAll(PAGE_TOKEN_RE)];
    const cuts = [0, ...tokens.flatMap((m) => [m.index, m.index + m[0].length]), run.text.length];
    return cuts.slice(1).flatMap((to, i) => (to > cuts[i]! ? [{ ...run, text: run.text.slice(cuts[i], to) }] : []));
  });
}

/** The runs with the bookmark markers between them, inside the content controls that go on across them. */
function withBookmarks(whole: Run[], marks: readonly ExportBookmarkMark[], ctx: PartCtx): Run[] {
  const runs = tokensApart(whole, ctx);
  // At a shared offset what began earlier ends first, and a point bookmark ends last: Word
  // drops one that ends before it starts.
  const rank = (m: ExportBookmarkMark): number => (m.kind === "start" ? 1 : m.point ? 2 : 0);
  const points = new Set(marks.map((m) => (m.point ? m.id : undefined)));
  const sorted = marks.map((m) => {
    const all = points.has(m.id) ? undefined : textControlAt(runs, m.offset, ctx.sdts);
    return all ? { ...m, offset: m.kind === "start" ? all.from : all.to } : m;
  }).sort((a, b) => a.offset - b.offset || rank(a) - rank(b));
  const out: Run[] = [];
  let cum = 0;
  let mi = 0;
  const flush = (upto: number, next: Run | undefined): void => {
    if (mi === sorted.length || sorted[mi]!.offset > upto) return;
    const sdtPath = sharedControls(out.at(-1), next);
    while (mi < sorted.length && sorted[mi]!.offset <= upto) out.push(edgeRun(bookmarkEl(sorted[mi++]!), sdtPath));
  };
  let ri = 0;
  while (ri < runs.length) {
    if (FORM_ENDS.has(runs[ri]!)) {
      out.push(runs[ri++]!);
      continue;
    }
    flush(cum, runs[ri]);
    // Built-in inline fields stay whole: a bookmark that falls between fields lands at the
    // right boundary; one inside a field result comes just after it (a field result is
    // atomic on re-import anyway).
    const fid = runs[ri]!.style.fieldId;
    const def = fid ? ctx.fields?.[fid] : undefined;
    if (fid && def && def.kind === "builtin") {
      const seg: Run[] = [];
      while (ri < runs.length && runs[ri]!.style.fieldId === fid) seg.push(runs[ri++]!);
      const [from, end] = [cum, cum + textOfRuns(seg).length];
      // But of what a kept field shows, a part can have come or gone.
      const suggested = def.spec || isForeignField(def) || isAddinField(def) ? undefined : textMarks(ctx);
      let rest = seg;
      for (let i = mi; suggested && sorted[i] && sorted[i]!.offset < end;) {
        const { id, offset } = sorted[i]!;
        if (offset <= from || !suggested.has(id)) { i++; continue; }
        const [head, tail] = splitRunsAt(rest, offset - cum);
        out.push(...head);
        const edge = edgeRun(bookmarkEl(sorted.splice(i, 1)[0]!), sharedControls(out.at(-1), tail[0]));
        edge.style.fieldId = fid;
        out.push(edge);
        [rest, cum] = [tail, offset];
      }
      out.push(...rest);
      cum = end;
    } else {
      const run = runs[ri]!;
      const end = cum + run.text.length;
      // Split a plain run at any bookmark marker that falls strictly inside it, so
      // the marker lands at its exact character offset rather than snapping to the
      // run's END boundary (which would grow the bookmarked span every save once
      // adjacent same-style runs coalesce on import). Atomic runs are never split —
      // a marker inside a field (handled above), equation, symbol, note reference,
      // or page-number token flushes at the boundary, which re-imports as one unit.
      const atomic = EDGES.has(run) || !!(run.style.equation || run.style.symbol || run.style.footnoteRef
        || run.style.endnoteRef || (ctx.fieldTokens && PAGE_TOKEN_TEST.test(run.text)));
      if (!atomic && mi < sorted.length && sorted[mi]!.offset < end) {
        let pos = cum;
        while (mi < sorted.length && sorted[mi]!.offset < end) {
          const at = sorted[mi]!.offset;
          if (at > pos) out.push({ ...run, text: run.text.slice(pos - cum, at - cum) });
          flush(at, run); // the marker(s) exactly at this offset, mid-run
          pos = at;
        }
        if (pos < end) out.push({ ...run, text: run.text.slice(pos - cum) });
      } else {
        out.push(run);
      }
      cum = end;
      ri++;
    }
  }
  flush(Infinity, undefined);
  return out;
}

/** The form of Word's ids (ST_LongHexNumber). It doesn't open a file with another. */
export const isLongHex = (id: string | undefined): id is string => id !== undefined && /^[0-9a-f]{8}$/i.test(id);

/** w14:paraId/textId attributes for a paragraph's `<w:p>`, or undefined when the
 *  paragraph has no id or its id was already emitted (paraIds are doc-unique, so a
 *  copy/paste clone must not re-emit a colliding id). Marks the id as seen. */
function paraIdAttrs(p: Paragraph, ctx: PartCtx): Record<string, string> | undefined {
  if (!isLongHex(p.paraId) || ctx.seenParaIds.has(p.paraId)) return undefined;
  ctx.seenParaIds.add(p.paraId);
  const a: Record<string, string> = { "w14:paraId": p.paraId };
  if (isLongHex(p.textId)) a["w14:textId"] = p.textId;
  return a;
}

/** What is drawn beyond an object in line with the text, which has room in its line. */
const effectXml = (b: ImageBlock | ShapeBlock): string => {
  const { overPx, besidePx } = turnedBox(b);
  const [l, t, below] = [besidePx, Math.max(overPx, b.spacing?.effectAbovePx ?? 0), Math.max(overPx, b.spacing?.effectBelowPx ?? 0)].map(pxToEmu);
  return l || t || below ? el("wp:effectExtent", { l: l!, t: t!, r: l!, b: below! }) : "";
};

/** wp14:anchorId/editId attributes for a drawing's wp:inline|wp:anchor, or `{}` when
 *  the drawing has no id or its anchorId was already emitted (drawing ids are
 *  doc-unique, so a copy/pasted image/shape must not re-emit a colliding id). Marks
 *  it seen. Returns `{}` (not undefined) so it spreads cleanly into an attr literal. */
function drawingIdAttrs(drawingId: { anchorId?: string; editId?: string } | undefined, ctx: PartCtx): Record<string, string> {
  const anchorId = drawingId?.anchorId;
  if (!isLongHex(anchorId) || ctx.seenDrawingIds.has(anchorId)) return {};
  ctx.seenDrawingIds.add(anchorId);
  const a: Record<string, string> = { "wp14:anchorId": anchorId };
  if (isLongHex(drawingId?.editId)) a["wp14:editId"] = drawingId.editId;
  return a;
}

// ---------------------------------------------------------------------------
// Tables

/** `none`: what isn't there though the table has it. */
function bordersXml(tag: string, b: CellBorders | TableBorders, none: readonly (Side | keyof TableBorders)[] = []): string {
  // CT_TblBorders / CT_TcBorders share the top/left/bottom/right prefix; the two
  // interior edges (insideH/insideV) follow and exist only on table-level borders.
  const inside = b as TableBorders;
  const side = (e: keyof TableBorders): string => (!inside[e] && none.includes(e) ? el(`w:${e}`, { "w:val": "nil" }) : borderEdgeXml(e, inside[e]));
  const inner =
    side("top") + side("left") + side("bottom") + side("right") +
    side("insideH") + side("insideV");
  // Always emit the element when a borders object is present, even with no edges:
  // an empty <w:tcBorders/> is the author's explicit "no borders", which the
  // importer keys on (bordersSpecified) to suppress the renderer's gray default
  // grid. Dropping it reverts a borderless table to that grid on reopen.
  return el(tag, undefined, inner);
}

const cellWidthXml = (w: NonNullable<TableCell["preferredWidth"]>, width: number | undefined): string =>
  width !== undefined
    ? el("w:tcW", { "w:w": width, "w:type": "dxa" })
    : w.type === "pct"
    ? el("w:tcW", { "w:w": Math.round(w.px * 5000), "w:type": "pct" })
    : el("w:tcW", { "w:w": pxToTwips(w.px), "w:type": "dxa" });

/** `width`: in twips, instead of what the cell says about itself. */
function cellXml(cell: TableCell, ctx: PartCtx, vMergeRestart: boolean, width: number | undefined, none: readonly Side[]): string {
  const pr: string[] = [];
  // w:tcW preferred width (precedes w:gridSpan per CT_TcPr). pct: px holds the
  // 0..1 fraction of the table width → fiftieths of a percent.
  if (cell.preferredWidth) pr.push(cellWidthXml(cell.preferredWidth, width));
  if (cell.colSpan && cell.colSpan > 1) pr.push(el("w:gridSpan", { "w:val": cell.colSpan }));
  // vMerge restart opens a vertical merge whose continue cells are synthesized in
  // the rows below (see tableXml). gridSpan precedes vMerge per CT_TcPr.
  if (vMergeRestart) pr.push(el("w:vMerge", { "w:val": "restart" }));
  // A concrete fill wins; else an explicit clear (issue #150) re-emits the empty
  // w:shd so a cell "No Color" over a shaded table/table-style survives round-trip.
  if (cell.shading) pr.push(shdFillXml(cell.shading));
  else if (cell.shadingCleared) pr.push(shdClearXml());
  if (cell.borders) pr.push(bordersXml("w:tcBorders", cell.borders, none));
  // w:noWrap (CT_OnOff) precedes w:tcMar per CT_TcPr.
  if (cell.noWrap) pr.push(el("w:noWrap"));
  // Cell padding (w:tcMar). The importer resolves every side onto cell.margin, so
  // omitting it would re-import as Word's default (0 top/bottom) — silently
  // shrinking every row and drifting page count. Emit all four sides to round-trip.
  if (cell.margin) pr.push(cellMarginXml("w:tcMar", cell.margin));
  // w:textDirection + w:tcFitText follow w:tcMar and precede w:vAlign per CT_TcPr.
  if (cell.textDirection) pr.push(el("w:textDirection", { "w:val": cell.textDirection }));
  if (cell.fitText) pr.push(el("w:tcFitText"));
  // w:vAlign (vertical content alignment) follows w:tcMar per CT_TcPr. "top" is the
  // default, so only center/bottom are emitted.
  if (cell.vAlign === "center" || cell.vAlign === "bottom") pr.push(el("w:vAlign", { "w:val": cell.vAlign }));
  // w:hideMark is the LAST child of CT_TcPr.
  if (cell.hideMark) pr.push(el("w:hideMark"));
  // Word enforces CT_TcPr's xsd:sequence (e.g. w:tcBorders must precede w:shd) —
  // sort to schema order (issue #180).
  const tcPr = el("w:tcPr", undefined, orderChildren(pr, TCPR_ORDER).join(""));
  // A cell must contain at least one paragraph. A table in it has its edge at its indent in every mode.
  const content = cell.blocks.length > 0 ? emitBlocks(cell.blocks, 0, { ...ctx, mode: { value: 15, said: true } }) : el("w:p");
  return el("w:tc", undefined, tcPr + content);
}

/** An active vertical merge, keyed by its START column: how many continue rows
 *  remain, how many grid columns it spans, and the owner and its width. */
interface PendingMerge {
  remaining: number;
  span: number;
  cell: TableCell;
  width: number | undefined;
  none: readonly Side[];
}

type Side = "top" | "left" | "bottom" | "right";

/** A synthesized w:vMerge="continue" cell for one band of an open vertical merge.
 *  Word renders a merged cell's edges from its constituent cells, NOT the restart
 *  cell alone: the side borders repeat on every band, and the merged region's
 *  bottom is taken from the FINAL continue cell. We mirror the owner's borders
 *  onto each band so Word draws the same box the engine paints from the owner. Its width
 *  and padding, and the height of its paragraph, count in Word as those of any cell do:
 *  they are the owner's, or what the file had there (`read`). */
function continueCellXml(m: PendingMerge, read: XmlNode | undefined): string {
  const { borders, preferredWidth, margin } = m.cell;
  const pr: string[] = [];
  const was = read && childOf(read, "w:tcPr");
  if (preferredWidth && (!was || m.width !== undefined)) pr.push(cellWidthXml(preferredWidth, m.width));
  if (was) pr.push(...children(was).filter((c) => c.tagName !== "w:tcBorders" && (c.tagName !== "w:tcW" || m.width === undefined)).map((c) => xmlOf(c, PLAIN) ?? ""));
  else if (margin) pr.push(cellMarginXml("w:tcMar", margin));
  if (m.span > 1) pr.push(el("w:gridSpan", { "w:val": m.span })); // gridSpan precedes vMerge per CT_TcPr
  pr.push(el("w:vMerge", { "w:val": "continue" }));
  if (borders) {
    const isFinalBand = m.remaining === 1; // last continue row owns the merge's bottom edge
    const b: CellBorders = {};
    if (borders.left) b.left = borders.left;
    if (borders.right) b.right = borders.right;
    if (isFinalBand && borders.bottom) b.bottom = borders.bottom;
    const none = m.none.filter((e) => e !== "top" && (e !== "bottom" || isFinalBand));
    // A file may switch a line off beside one row of the merged cell only.
    const said = was && childOf(was, "w:tcBorders");
    for (const side of ["left", "right", "bottom"] as const) {
      const edge = said && childOf(said, `w:${side}`);
      if (!edge || !(edge.attributes["w:val"] === "nil" || (edge.attributes["w:val"] === "none" && Number(edge.attributes["w:sz"])))) continue;
      delete b[side];
      if (!none.includes(side)) none.push(side);
    }
    if (b.left || b.right || b.bottom || none.length > 0) pr.push(bordersXml("w:tcBorders", b, none));
  }
  const p = read && childOf(read, "w:p");
  const pPr = p && childOf(p, "w:pPr"); // and nothing else: whoever can edit the document could have put it there
  return el("w:tc", undefined, el("w:tcPr", undefined, orderChildren(pr, TCPR_ORDER).join("")) + el("w:p", undefined, (pPr && xmlOf(pPr, PLAIN)) ?? ""));
}

/** The continued cells of a row as the file had them, if there are still as many. */
function continuedAsRead(props: RowProps | undefined, count: number): XmlNode[] | undefined {
  const [xml] = carriedXml(props?.carried, "continued");
  const cells = xml ? els(rootEl(parseXml(xml, "document.xml"), "w:tr")!, "w:tc") : [];
  return cells.length === count ? cells : undefined;
}

/** Whether a cell stands for columns that a row leaves out, because it did when it was read and
 *  nothing has been done to it since. Those of a file have a margin, unlike it. */
export function isGap({ blocks, borders, margin, shading, rowSpan }: TableCell): boolean {
  const [only, ...more] = blocks;
  return more.length === 0 && only?.kind === "paragraph" && textOfRuns(only.runs) === "" && !rowSpan && !shading && !margin && !!borders && Object.keys(borders).length === 0;
}

interface Gaps {
  before: number;
  after: number;
}

/** How many columns a row leaves out at its start and end. `pending`: the merges from above. */
function gapsOf({ cells, props }: TableRow, pending: readonly (PendingMerge | undefined)[]): Gaps {
  let [before, end] = [0, 0];
  const placed = cells.map((cell) => {
    for (let m = pending[end]; m && m.remaining > 0; m = pending[end]) end += m.span;
    const start = end;
    return { cell, start, end: (end += cell.colSpan ?? 1) };
  });
  if (props?.carried?.["w:gridBefore"]) for (const p of placed) if (p.start === before && isGap(p.cell)) before = p.end;
  end = pending.length;
  if (props?.carried?.["w:gridAfter"]) for (const p of placed.reverse()) if (p.end === end && isGap(p.cell)) end = p.start;
  return before < end ? { before, after: pending.length - end } : { before: 0, after: 0 }; // a row needs a cell
}

/** w:trPr — row properties. w:cantSplit/w:tblHeader are on/off toggles; w:trHeight
 *  carries the height in twips + the hRule. Returns "" when there are no props, so
 *  a plain row emits no w:trPr. */
function rowPrXml(props: RowProps | undefined, gaps: Gaps): string {
  if (!props) return "";
  const pr: string[] = [];
  if (props.cantSplit) pr.push(el("w:cantSplit"));
  if (props.height) pr.push(el("w:trHeight", { "w:val": pxToTwips(props.height.value), "w:hRule": props.height.rule }));
  if (props.repeatHeader) pr.push(el("w:tblHeader"));
  // These may stand in any order.
  for (const xml of carriedXml(props.carried, "trPr")) {
    const [, what, side] = /^<w:(grid|w)(Before|After)/.exec(xml) ?? [];
    const gap = side === "Before" ? gaps.before : gaps.after;
    if (!what) pr.push(xml);
    else if (gap && what === "grid") pr.push(el(`w:grid${side}`, { "w:val": gap }));
    else if (gap && props.carried![`w:grid${side}`]!.includes(`"${gap}"`)) pr.push(xml);
  }
  return pr.length > 0 ? el("w:trPr", undefined, pr.join("")) : "";
}

/** Build per-row cells, re-synthesizing the w:vMerge "continue" cells the
 *  importer dropped: a rowSpan=N owner needs N-1 continue cells stacked below it
 *  in the following rows. A continue cell carries the owner's gridSpan (so a
 *  colSpan+rowSpan merge stays one logical cell — emitting one continue per
 *  column would make the importer bump rowSpan once PER column) and the owner's
 *  borders (so Word draws the merged region's sides/bottom rather than its gray
 *  gridlines). */
/** The edges that a table style draws for the whole table. */
function linesOfStyle(styles: Record<string, TableStyle> | undefined, id: string | undefined): string[] {
  if (!styles || id === undefined || !styles[id]) return [];
  const inside = new Map<string, string>();
  const chain: TableStyle[] = [];
  for (let s: TableStyle | undefined = styles[id]; s && !chain.includes(s); s = s.basedOn ? styles[s.basedOn] : undefined) chain.unshift(s);
  for (const xml of chain.flatMap((s) => carriedXml(s.carried, "tableStyleBorders"))) inside.set(/^<w:(\w+)/.exec(xml)![1]!, xml);
  return [...Object.keys(resolveTableStyle(styles, id).wholeTable?.borders ?? {}), ...[...inside].filter(([, xml]) => !/w:val="(nil|none)"/.test(xml)).map(([edge]) => edge)];
}

function tableXml(source: TableBlock, ctx: PartCtx): string {
  const place = ctx.tables && tablePlace(ctx.tables.part, ctx.tables.count++);
  const table = withTableLines(source);
  const colCount = gridColumnCount(table);
  const mode = table.widthMode ?? "fixed";
  const { widths, asRead } = columnWidths(table, ctx.tableRoom?.get(table.id) ?? 9000);
  const grid = widths.map((w) => el("w:gridCol", { "w:w": w })).join("");
  // Word goes by the cells where they and the columns differ, as after dragging a column.
  const widthAt = (col: number, span: number): number | undefined =>
    mode === "fixed" && !asRead ? widths.slice(col, col + span).reduce((a, b) => a + b, 0) : undefined;

  // A cell's lines are all it has here. In Word, where it says nothing, it has those of the table,
  // of the row's own table properties and of the table style: so say what it hasn't. What only a
  // condition of the style draws is said only of a table whose lines were read with those: a
  // document stored before has none of them in its cells, and Word draws them all the same.
  const all = table.carried?.[LINES_READ] !== undefined || table.rows.some((r) => r.props?.carried?.["w:tblPrEx"] !== undefined);
  const drawn = new Set<string>([...Object.keys(table.defaultBorders ?? {}), ...linesOfStyle(ctx.tableStyles, table.styleId)]);
  const lined = new Set<keyof TableBorders>();
  const none = ({ borders }: TableCell, row: number, rows: number, col: number, span: number): Side[] => {
    if (!borders) return [];
    const at = { top: row === 0 ? "top" : "insideH", bottom: row + rows >= table.rows.length ? "bottom" : "insideH", left: col === 0 ? "left" : "insideV", right: col + span >= colCount ? "right" : "insideV" } as const;
    return (["top", "left", "bottom", "right"] as const).filter((e) => {
      if (borders[e]) lined.add(at[e]);
      return !borders[e] && (all || drawn.has(at[e]));
    });
  };

  // A picture that is wider than its cell is drawn smaller here, and cut off in Word.
  const inCell = (cell: TableCell, col: number, span: number): PartCtx => {
    const { left, right } = cell.margin ?? DEFAULT_CELL_MARGIN;
    return { ...ctx, cellRoomPx: asRead ? undefined : Math.max(8, widths.slice(col, col + span).reduce((a, b) => a + b, 0) / 15 - left - right) };
  };

  // Active vertical merges, indexed by their START column (covered columns stay
  // undefined — we emit one gridSpan'd continue cell and skip past them).
  const pending = new Array<PendingMerge | undefined>(colCount).fill(undefined);

  // Emit every continue cell occupying columns from `col` onward, stopping at a
  // free column. Returns the advanced column index.
  const emitContinues = (col: number, out: string[]): number => {
    while (col < colCount) {
      const m = pending[col];
      if (!m || m.remaining <= 0) break;
      out.push(continueCellXml(m, continued?.shift()));
      m.remaining--;
      if (m.remaining <= 0) pending[col] = undefined;
      col += m.span;
    }
    return col;
  };

  const rowsXml: string[] = [];
  const room = ctx.verticalRoom?.get(table.id);
  const vertical = room?.heights ?? verticalRowHeights(table.rows);
  let continued: XmlNode[] | undefined;
  for (const [at, row] of table.rows.entries()) {
    continued = continuedAsRead(row.props, pending.filter((m) => m && m.remaining > 0).length);
    let col = 0;
    const out: string[] = [];
    const gaps = gapsOf(row, pending);
    const wider = new Map<number, string>();
    for (const given of row.cells) {
      // Continue cells for merges still spanning down from a row above.
      col = emitContinues(col, out);
      const wide = mode === "fixed" || given.preferredWidth ? undefined : room?.widths.get(`${at},${col}`);
      const cell: TableCell = !wide ? given : { ...given, preferredWidth: mode === "autofitWindow" ? { type: "pct", px: wide.share } : { type: "abs", px: wide.px } };
      if (wide) wider.set(col, mode === "autofitWindow" ? `p${Math.round(wide.share * 5000)}` : `d${pxToTwips(wide.px)}`);
      const span = cell.colSpan ?? 1;
      if (col < gaps.before || col >= colCount - gaps.after) {
        col += span;
        continue;
      }
      if (cell.rowSpan && cell.rowSpan > 1) {
        const without = none(cell, at, cell.rowSpan, col, span);
        out.push(cellXml(cell, inCell(cell, col, span), true, widthAt(col, span), without));
        pending[col] = { remaining: cell.rowSpan - 1, span, cell, width: widthAt(col, span), none: without };
      } else {
        out.push(cellXml(cell, inCell(cell, col, span), false, widthAt(col, span), none(cell, at, 1, col, span)));
      }
      col += span;
    }
    // Trailing columns still under a span.
    col = emitContinues(col, out);
    const own = row.props?.height;
    if (room && place && vertical[at] !== undefined) ctx.tables!.rooms.push(sayRoom(rowPlace(place, at, table.rows.length, row.cells), { height: pxToTwips(vertical[at]), own: own && pxToTwips(own.value), widths: wider }));
    rowsXml.push(el("w:tr", undefined, carriedXml(row.props?.carried, "exceptions").join("") + rowPrXml(vertical[at] === undefined ? row.props : { ...row.props, height: { value: vertical[at], rule: "atLeast" } }, gaps) + out.join("")));
  }

  // w:tblStyle (style reference) must precede the rest of tblPr; w:tblLook records
  // which conditional bands are active. Cells still carry concrete (baked) tcPr, so
  // the table renders correctly even without the style.
  const styleRef = table.styleId ? el("w:tblStyle", { "w:val": table.styleId }) : "";
  const look = table.styleId && table.condOverrides ? tblLookXml(table.condOverrides) : "";
  // Column-sizing strategy. Autofit is hint-based: we emit w:tblLayout="autofit"
  // (+ a 100% w:tblW for "fit to window") and let Word re-autofit from the
  // w:gridCol hints, which carry our last-known column snapshot (see "Known
  // limitations" in README.md).
  // A preferred TOTAL width is honored only in fixed layout; emit it as the real
  // w:tblW (absolute dxa or percentage) so it round-trips instead of the auto width.
  const pref = mode === "fixed" || (mode === "autofitWindow" && table.preferredWidth?.type === "pct") ? table.preferredWidth : undefined;
  const verbatim = asRead && sizeAsRead(table) ? carriedXml(table.carried, "tableSize").filter((x) => x !== "<w:tblLayout/>") : undefined;
  const tblWEl = verbatim ? "" :
    mode === "autofitWindow" && !pref
      ? el("w:tblW", { "w:w": 5000, "w:type": "pct" })
      : pref?.type === "px"
        ? el("w:tblW", { "w:w": pxToTwips(pref.value), "w:type": "dxa" })
        : pref?.type === "pct"
          ? el("w:tblW", { "w:w": Math.round(pref.value * 50), "w:type": "pct" })
          : el("w:tblW", { "w:w": 0, "w:type": "auto" });
  const tblLayoutEl = verbatim ? "" : el("w:tblLayout", { "w:type": mode === "fixed" ? "fixed" : "autofit" });
  // w:jc sits between w:tblW and w:tblLayout in CT_TblPrBase's element order.
  const jcEl = table.align && table.align !== "left" ? el("w:jc", { "w:val": table.align }) : "";
  // Table-level defaults (issue #48): w:tblBorders / w:shd / w:tblCellMar. Per
  // CT_TblPrBase ordering these sit tblBorders → shd → tblLayout → tblCellMar, so
  // borders/shd precede w:tblLayout and the cell-margin default follows it. Emitting
  // them at tblPr level round-trips the table-wide defaults (cells keep their own
  // overrides) instead of losing them to the resolved per-cell copies.
  // "None" for the whole table, where no cell along an edge has a line and the style could give one.
  const bordersEl = table.defaultBorders ? bordersXml("w:tblBorders", table.defaultBorders, table.styleId === undefined ? [] : (["top", "left", "bottom", "right", "insideH", "insideV"] as const).filter((e) => !lined.has(e))) : "";
  const shdEl = table.defaultShading ? shdFillXml(table.defaultShading) : "";
  // A cell that says nothing has the padding it is laid out with here. In Word it would have none.
  const cellMar = table.defaultCellMargin ?? (table.rows.some((r) => r.cells.some((c) => !c.margin)) ? DEFAULT_CELL_MARGIN : undefined);
  const cellMarEl = cellMar ? cellMarginXml("w:tblCellMar", cellMar) : "";
  // Minor & advanced props (issue #61). Per CT_TblPrBase ordering: w:tblOverlap and
  // w:bidiVisual sit right after w:tblStyle (before w:tblW); w:tblInd follows w:jc
  // (before w:tblBorders); w:tblCaption/w:tblDescription are the final children
  // (after w:tblLook).
  const overlapEl = table.overlap ? el("w:tblOverlap", { "w:val": table.overlap }) : "";
  const bidiEl = table.bidiVisual ? el("w:bidiVisual") : "";
  const ofText = ctx.mode.value < 15 && !jcEl && (table.indentPx !== undefined || ctx.mode.said);
  const indentPx = (table.indentPx ?? 0) + (ofText ? (table.rows[0]?.cells[0]?.margin ?? cellMar ?? DEFAULT_CELL_MARGIN).left : 0);
  const tblIndEl = ofText || indentPx ? el("w:tblInd", { "w:w": pxToTwips(indentPx), "w:type": "dxa" }) : "";
  const captionEl = table.caption ? el("w:tblCaption", { "w:val": table.caption }) : "";
  const descEl = table.description ? el("w:tblDescription", { "w:val": table.description }) : "";
  const tblPr = el("w:tblPr", undefined,
    orderChildren([styleRef, overlapEl, bidiEl, tblWEl, jcEl, tblIndEl, bordersEl, shdEl, tblLayoutEl, cellMarEl, look, captionEl, descEl, ...(verbatim ?? []), ...carriedXml(table.carried, "tblPr")].filter((x) => x !== ""), TBLPR_ORDER).join(""));
  return el("w:tbl", undefined, tblPr + el("w:tblGrid", undefined, grid) + rowsXml.join(""));
}

/** w:tblCellMar — the table-wide default cell padding (all four sides), and w:tcMar, a cell's
 *  own, which overrides it per side. */
function cellMarginXml(tag: "w:tblCellMar" | "w:tcMar", m: { top: number; right: number; bottom: number; left: number }): string {
  return el(tag, undefined,
    el("w:top", { "w:w": pxToTwips(m.top), "w:type": "dxa" }) +
    el("w:left", { "w:w": pxToTwips(m.left), "w:type": "dxa" }) +
    el("w:bottom", { "w:w": pxToTwips(m.bottom), "w:type": "dxa" }) +
    el("w:right", { "w:w": pxToTwips(m.right), "w:type": "dxa" }),
  );
}

function tblLookXml(o: TableCondOverrides): string {
  return el("w:tblLook", {
    "w:firstRow": o.firstRow ? "1" : "0",
    "w:lastRow": o.lastRow ? "1" : "0",
    "w:firstColumn": o.firstCol ? "1" : "0",
    "w:lastColumn": o.lastCol ? "1" : "0",
    "w:noHBand": o.bandRows ? "0" : "1",
    "w:noVBand": o.bandCols ? "0" : "1",
  });
}

// ---------------------------------------------------------------------------
// Blocks / sections

export function blockXml(block: Block, ctx: PartCtx): string {
  if (block.kind === "paragraph") return paragraphXml(block, ctx);
  if (block.kind === "table") return tableXml(block, ctx);
  if (block.kind === "equation") return equationParagraphXml(block, ctx);
  if (block.kind === "custom") return customBlockXml(block, ctx);
  const xml = block.kind === "shape" ? shapeParagraphXml(block, ctx) : imageParagraphXml(block, ctx);
  const said = carriedXml(block.carried, "objectPPr");
  if (said.length === 0 || !xml.startsWith("<w:p><w:pPr>")) return xml;
  const isIndent = (s: string): boolean => s.startsWith("<w:ind ");
  return xml
    .replace("<w:pPr>", (all) => all + said.filter((s) => !isIndent(s)).join(""))
    .replace(NO_INDENT, () => said.find(isIndent) ?? NO_INDENT);
}

/** A registered custom block has no native OOXML. If its type supplies `toOOXML`
 *  (and the type is registered in THIS export context — note client-side export
 *  runs in a worker with its own registry), use it; otherwise export is lossy: an
 *  empty placeholder paragraph plus a `custom-block-dropped` warning so the loss
 *  is explicit rather than silent. */
function customBlockXml(block: CustomBlock, ctx: PartCtx): string {
  if (block.customType === CARRIED_OBJECT) {
    const xml = ctx.parts && objectXml(block.data, ctx);
    if (xml) {
      const { align } = block.data as CarriedObject;
      return objectParagraphXml(block.spacing, align === "center" || align === "right" ? align : "left", xml, ""); // the import doesn't note its indent, so that of the style stays
    }
    ctx.warn("object-dropped", "a chart or diagram");
    return el("w:p");
  }
  if (isBibliography(block) && ctx.citing) return bibliographyXml(block, ctx);
  const type = getBlockType(block.customType);
  if (type?.toOOXML) {
    try {
      return type.toOOXML(block.data);
    } catch (err) {
      console.error(`[canvas-word] custom block "${block.customType}" toOOXML() threw`, err);
    }
  }
  ctx.warn("custom-block-dropped", block.customType);
  return el("w:p"); // placeholder so surrounding block indices/anchoring stay sane
}

/** The size of an equation's letters: without one, Word takes that of the paragraph's style. */
function equationLook(px: number): string {
  const size = { "w:val": pxToHalfPoints(px) };
  return el("w:rPr", undefined, el("w:rFonts", { "w:ascii": "Cambria Math", "w:hAnsi": "Cambria Math" }) + el("w:sz", size) + el("w:szCs", size));
}

/** Display equation -> a block-level `m:oMathPara` (Word's block math is a sibling
 *  of w:p in the body, not wrapped in one), carrying the equation's alignment in
 *  `m:oMathParaPr/m:jc`. The inner content is always the `m:oMath` (display form),
 *  regardless of the stored `display` flag.
 *
 *  Takes `ctx` so `blockXml` dispatches every block kind through a uniform
 *  ctx-aware serializer. The equation's `fieldId` / `sdtPath` wrappers are applied
 *  upstream by `emitBlocks` (block-level `w:sdt`) and `emitLeafBlocks` /
 *  `fieldRegionXml` (complex field region) — identical to paragraphs, tables and
 *  images — so an equation inside a content control or captured field round-trips.
 *  The OMML body itself is self-contained (no rels/media), hence `ctx` is unused
 *  here; threading it keeps the dispatch symmetric and ready for any future need. */
function equationParagraphXml(block: EquationBlock, ctx: PartCtx): string {
  void ctx; // see above: OMML body needs no part context; kept for dispatch parity
  const oMath = mathmlToOmml({ ...block.equation, display: false }, equationLook(EQUATION_DISPLAY_PX * (block.scale ?? 1))); // inner m:oMath only
  const jc = block.align === "left" ? "left" : block.align === "right" ? "right" : "center";
  const pr = el("m:oMathParaPr", undefined, el("m:jc", { "m:val": jc }));
  const mathPara = el("m:oMathPara", undefined, pr + oMath);
  const pPr = el("w:pPr", undefined, objectSpacingXml(block.spacing));
  // m:oMathPara is NOT a valid child of w:body — Word (and the schema) require a
  // display equation to live inside a paragraph, exactly as Word writes it. The
  // importer reads an m:oMathPara found inside a w:p back to a display EquationBlock
  // (documentParser.walkBlocks), so this round-trips (issue #193).
  return el("w:p", undefined, pPr + mathPara);
}

/** Emit a block list, reconstructing NESTED block-level content controls from each
 *  block's `sdtPath` (outer→inner) by longest-common-prefix grouping. A block-level
 *  w:sdt wraps whole paragraphs/tables (incl. run-less blocks) directly in its
 *  w:sdtContent — simpler than a field region (no synthetic boundary paragraph).
 *  The leaf span (blocks with no control at this depth) runs the toc/field/plain
 *  dispatch in `emitLeafBlocks`, so block sdt is the OUTER wrapper of any field
 *  region or TOC at the same location. */
export function emitBlocks(blocks: Block[], depth: number, ctx: PartCtx): string {
  if (depth === 0) ctx = { ...ctx, edges: regionEdges(blocks, ctx) };
  let out = "";
  let i = 0;
  while (i < blocks.length) {
    const path = blocks[i]!.sdtPath;
    if (!path || path.length <= depth) {
      const seg: Block[] = [];
      while (i < blocks.length && (blocks[i]!.sdtPath?.length ?? 0) <= depth) seg.push(blocks[i++]!);
      out += emitLeafBlocks(seg, ctx);
    } else {
      const id = path[depth]!;
      const seg: Block[] = [];
      while (i < blocks.length && blocks[i]!.sdtPath?.[depth] === id) seg.push(blocks[i++]!);
      out += controlXml(ctx.sdts[id], emitBlocks(seg, depth + 1, ctx), ctx, ctx.numberIn !== undefined && seg.some((b) => b.id === ctx.numberIn));
    }
  }
  return out;
}

/** Per-block dispatch over a contiguous span carrying no (further) block control:
 *  contiguous TOC entries → one live TOC field; contiguous same-fieldId blocks →
 *  one complex field region; otherwise a plain block. */
function emitLeafBlocks(blocks: Block[], ctx: PartCtx): string {
  const parts: string[] = [];
  /** What the next paragraph begins with. */
  let lead = "";
  /** Whether it begins a new page. */
  let onNewPage = false;
  /** The blocks that are in the last paragraph, while more can follow. */
  let pieces: Piece[] = [];
  const close = (): void => {
    if (pieces.length > 1) parts[parts.length - 1] = joinedXml(pieces, ctx);
    pieces = [];
  };
  for (let i = 0; i < blocks.length; i++) {
    const b = blocks[i]!;
    const p = b.kind === "paragraph" ? b : undefined;
    if (isTocEntry(b)) {
      const group: Paragraph[] = [];
      const { tocId } = b.style.tocEntry!;
      while (i < blocks.length && isTocEntry(blocks[i]!) && (blocks[i] as Paragraph).style.tocEntry!.tocId === tocId) group.push(blocks[i++] as Paragraph);
      i--;
      close();
      parts.push(tocFieldXml(group, ctx));
    } else {
      const next = blocks[i + 1];
      // What floats is in the paragraph that it stands beside, or that would have a line more
      // in front of it. So is a page break that was in it.
      // Not once it has text, or none any more: the line in front of the break, or behind it, would be new.
      const breaksInside = p?.style.pageBreakBefore && p.style.carried?.[HOLDS] === "own" && isEmptyParagraph(p) === (p.style.pageBreakOnly !== undefined);
      const holds = p && isEmptyParagraph(p) && !ctx.edges?.get(b) && !ctx.bookmarksByBlock.has(p.id) && !p.style.columnBreakBefore ? p.style.carried?.[HOLDS] : undefined;
      if (p && isPageStart(p) && next && !ctx.edges?.get(b) && !ctx.bookmarksByBlock.has(p.id) && !p.style.sectionBreak && !p.style.columnBreakBefore && (!p.style.pageBreakBefore || canBeginPage(next, ctx))) {
        onNewPage ||= p.style.pageBreakBefore === true;
        continue;
      }
      if (holds === "after" && p!.style.pageBreakBefore && !p!.style.sectionBreak && next && next.kind !== "paragraph" && next.kind !== "table") {
        lead += PAGE_BREAK;
        continue;
      }
      if (floats(b) && !ctx.edges?.get(b) && next && (floats(next) || (next.kind === "paragraph" && !isTocEntry(next)) || saysOf(next).includes("before")) && !ctx.edges?.get(next)) {
        lead += blockXml(b, ctx).slice("<w:p>".length, -"</w:p>".length);
        continue;
      }
      const before = blocks[i - 1];
      if (holds === "before" && lead === "" && (p!.style.pageBreakBefore || p!.style.sectionBreak) && before && before.kind !== "table" && !isTocEntry(before) && !ctx.edges?.get(before)) {
        close();
        const joined = atEnd(parts.at(-1), p!.style.pageBreakBefore ? PAGE_BREAK : "", () => (p!.style.sectionBreak && ctx.sectPr ? ctx.sectPr(p!.style.sectionBreak) : ""));
        if (joined) {
          // The space after a paragraph went to the last of what it was divided into.
          parts[parts.length - 1] = (before as Block).kind === "paragraph" ? joined.replace(/ w:after="\d+"/, ` w:after="${pxToTwips(p!.style.spaceAfterPx)}"`) : joined;
          continue;
        }
      }
      const captioned = next?.kind === "paragraph" && !String(next.style.carried?.[LOOSE] ?? "").includes("before") && next.style.namedStyle !== undefined && !!ctx.captionStyles?.has(next.style.namedStyle);
      const bare = breaksInside ? broken(p) : undefined;
      const itsEdges = bare && ctx.edges?.get(b);
      if (itsEdges) ctx.edges!.set(bare, itsEdges); // a field can begin or end in it
      const alone = atStart(bare ? paragraphXml(bare, ctx) : captioned ? keptWithNextXml(b, ctx) : blockXml(b, ctx), lead + (breaksInside ? PAGE_BREAK : ""));
      const plain = onNewPage ? newPageXml(alone) : alone;
      lead = "";
      onNewPage = false;
      const xml = b === ctx.emptyToc ? atEnd(atStart(plain, fldRun("begin") + instrRun(ctx.tocInstruction!) + fldRun("separate")), fldRun("end"), () => "")! : plain;
      // The beginning and the end of a field must be in a paragraph. Beside a table they get
      // one of their own, which is read as part of the field again. A picture has one.
      const edges = (b as Block).kind === "paragraph" ? undefined : ctx.edges?.get(b);
      const marks = (end: boolean): string => (edges ?? []).filter((e) => !!e.end === end).map((e) => e.xml).join("");
      const own = (runs: string): string => (runs ? el("w:p", undefined, runs) : "");
      const within = edges && (b as Block).kind === "image" ? atEnd(atStart(xml, marks(false)), marks(true), () => "") : undefined;
      const [begun, ended] = within ? ["", ""] : [own(marks(false)), own(marks(true))];
      const piece = begun || ended || b === ctx.emptyToc ? undefined : pieceOf(b, before, within ?? xml, breaksInside === true, captioned, ctx);
      if (piece && belongsTo(pieces, b, ctx)) pieces.push(piece);
      else {
        close();
        parts.push(begun + (within ?? xml) + ended);
        if (piece) pieces = [piece];
      }
    }
  }
  close();
  return parts.join("");
}

const PARAGRAPH = /^(<w:p(?: [^>]*[^/>])?>)(<w:pPr\/>|<w:pPr>.*?<\/w:pPr>)?/s;

/** Whether the page break in front of a block can be said in its paragraph. Not beside a tracked change, which may take that away. */
const canBeginPage = (b: Block, ctx: PartCtx): boolean =>
  b.kind === "paragraph" ? !isEmptyParagraph(b) && !b.style.pageBreakBefore && !b.style.tocEntry && !ctx.bookmarksByBlock.has(b.id) : b.kind !== "table";

function newPageXml(xml: string): string {
  const said = el("w:pageBreakBefore");
  if (!PARAGRAPH.test(xml)) return el("w:p", undefined, el("w:pPr", undefined, said)) + xml;
  return xml.replace(PARAGRAPH, (_, open: string, own = "") => {
    const pPr = own.replace(NO_NEW_PAGE, "");
    if (pPr.includes(said)) return open + pPr; // its text or style says so itself
    const inside = /^<w:pPr>(.*)<\/w:pPr>$/s.exec(pPr)?.[1] ?? "";
    const before = /^(?:<w:(?:pStyle|keepNext|keepLines)\b[^>]*\/>)*/.exec(inside)![0]; // the order of CT_PPr
    return `${open}<w:pPr>${before}${said}${inside.slice(before.length)}</w:pPr>`;
  });
}

/** A block that was only a part of its paragraph in the file, see PIECE. */
interface Piece {
  block: Block;
  /** Its paragraph as it would be alone. */
  tag: string;
  pPr: string;
  body: string;
  /** It has its page break in it. */
  breaksInside: boolean;
  keptWithNext: boolean;
}

const saysOf = (b: Block): string[] => String((b.kind === "paragraph" ? b.style.carried : b.kind === "image" || b.kind === "shape" ? b.carried : undefined)?.[PIECE] ?? "").split(" ");
const spaceOf = (b: Block): Pick<ParaStyle, "spaceBeforePx" | "spaceAfterPx"> => (b.kind === "paragraph" ? b.style : { spaceBeforePx: 0, spaceAfterPx: 0, ...("spacing" in b ? b.spacing : {}) });

function pieceOf(block: Block, before: Block | undefined, xml: string, breaksInside: boolean, keptWithNext: boolean, ctx: PartCtx): Piece | undefined {
  const paragraph = saysOf(block).some((x) => x === "before" || x === "after") && !floats(block) && xml.endsWith("</w:p>") ? PARAGRAPH.exec(xml) : null;
  if (!paragraph || (block.kind === "paragraph" && isPageBreakOnly(block))) return undefined;
  // A tracked change of a whole paragraph is one of this part only: with the others in it, they
  // would come or go too. That of a picture is said in the paragraph in front of it.
  const tracked = (b: Block | undefined): boolean => {
    const marks = (b?.kind === "paragraph" && ctx.bookmarksByBlock.get(b.id)) || [];
    const points = new Set(marks.filter((m) => m.point).map((m) => m.id)); // said at their ends
    return marks.some((m) => points.has(m.id) && isReviewMark(m.name));
  };
  if (tracked(block) || (block.kind !== "paragraph" && tracked(before))) return undefined;
  const [all, tag, pPr = ""] = paragraph;
  return { block, tag: tag!, pPr, body: xml.slice(all.length, -"</w:p>".length), breaksInside, keptWithNext };
}

/** Whether a block goes on with the paragraph of those before it: nobody put anything between
 *  them or made it look unlike them. One paragraph can't show that. */
function belongsTo(pieces: readonly Piece[], b: Block, ctx: PartCtx): boolean {
  const before = pieces.at(-1)?.block;
  if (!before || !saysOf(before).includes("after") || !saysOf(b).includes("before")) return false;
  // An empty line that somebody made beside a picture: one of the file has a line break.
  if ([before, b].some((x) => x.kind === "paragraph" && isEmptyParagraph(x)) && !saysOf(b).includes("line")) return false;
  if (b.kind === "paragraph" && (before.kind === "paragraph" || b.style.pageBreakBefore || b.style.columnBreakBefore)) return false;
  if ((before.kind === "paragraph" && before.style.sectionBreak) || spaceOf(before).spaceAfterPx !== 0 || spaceOf(b).spaceBeforePx !== 0) return false;
  const base = pieces.find((p) => p.block.kind === "paragraph")?.block as Paragraph | undefined;
  if (b.kind !== "paragraph") return alignOf(b) === alignOf(base ?? pieces[0]!.block);
  return base ? lookOf(b, base, ctx) === lookOf(base, base, ctx) : pieces.every((p) => alignOf(p.block) === alignOf(b));
}

/** Where a picture in a paragraph with this alignment is. */
const alignOf = (b: Block): string => {
  const align = b.kind === "paragraph" ? b.style.align : "align" in b ? b.align : undefined;
  return align === "center" || align === "right" ? align : "left";
};
/** What two parts of a paragraph have in common. Only the first is numbered, the others are as far in as its text. */
const lookOf = ({ style }: Paragraph, base: Paragraph, ctx: PartCtx): string => {
  const { sectionBreak: _s, pageBreakBefore: _p, keepWithNext: _k, carried: _c, list: _l, spaceBeforeAuto: _b, spaceAfterAuto: _a, ...look } = style;
  return pPrXml({ ...look, spaceBeforePx: 0, spaceAfterPx: 0, ...(base.style.list ? { indentLeftPx: 0 } : {}) }, ctx);
};

/** The one paragraph of all of them. */
function joinedXml(pieces: readonly Piece[], ctx: PartCtx): string {
  const [first, last] = [pieces[0]!, pieces.at(-1)!];
  const base = pieces.find((p) => p.block.kind === "paragraph");
  const { spaceBeforePx } = spaceOf(first.block);
  const { spaceAfterPx } = spaceOf(last.block);
  let pPr: string;
  if (base) {
    const p = base.block as Paragraph;
    const { sectionBreak: _, ...style } = (base.breaksInside ? broken(p) : p).style;
    pPr = pPrXml({ ...style, ...(first.pPr.includes("<w:pageBreakBefore/>") ? { pageBreakBefore: true } : {}), spaceBeforePx, spaceAfterPx, ...(last.keptWithNext ? { keepWithNext: true, carried: { ...style.carried, [LOOSE]: "" } } : {}) }, ctx, markRunOf(p));
  } else {
    pPr = first.pPr.replace(/ w:after="\d+"/, ` w:after="${pxToTwips(spaceAfterPx)}"`);
    if (last.keptWithNext && !pPr.includes("<w:keepNext")) pPr = pPr.replace("<w:pPr>", `<w:pPr>${el("w:keepNext")}`);
  }
  const sectPr = /<w:sectPr\b.*<\/w:sectPr>/s.exec(last.pPr)?.[0] ?? "";
  const body = pieces.map((p, i) => (i > 0 && saysOf(p.block).includes("line") ? el("w:r", undefined, el("w:br")) : "") + p.body).join("");
  return atEnd(`${(base ?? first).tag}${pPr}${body}</w:p>`, "", () => sectPr)!;
}

/** Puts runs at the start of a paragraph, or in one of their own if it isn't one. */
function atStart(xml: string, runs: string): string {
  if (runs === "") return xml;
  return PARAGRAPH.test(xml) ? xml.replace(PARAGRAPH, (all) => all + runs) : el("w:p", undefined, runs) + xml;
}

/** The same at its end, and a w:sectPr into its properties. */
function atEnd(xml: string | undefined, runs: string, sectPr: () => string): string | undefined {
  if (!xml?.endsWith("</w:p>") || !PARAGRAPH.test(xml)) return undefined;
  const withRuns = xml.slice(0, -"</w:p>".length) + runs + "</w:p>";
  const end = sectPr();
  return end === "" ? withRuns : withRuns.replace(PARAGRAPH, (_, open: string, pPr = "") => `${open}<w:pPr>${/^<w:pPr>(.*)<\/w:pPr>$/s.exec(pPr)?.[1] ?? ""}${end}</w:pPr>`);
}

/** One with its page break in it rather than before it. */
function broken(p: Paragraph): Paragraph {
  const { pageBreakBefore: _, ...style } = p.style;
  return { ...p, style };
}

/** What a caption follows. The layout keeps the two together by itself; Word has to be told. */
function keptWithNextXml(b: Block, ctx: PartCtx): string {
  if (b.kind === "paragraph") return blockXml(b, ctx);
  if (b.kind === "table") {
    const keep = (c: Block): Block => (c.kind === "paragraph" ? { ...c, style: { ...c.style, keepWithNext: true } } : c);
    const rows = b.rows.map((r, i) => (i < b.rows.length - 1 ? r : { ...r, cells: r.cells.map((c) => ({ ...c, blocks: c.blocks.map(keep) })) }));
    return tableXml({ ...b, rows }, ctx);
  }
  const xml = blockXml(b, ctx);
  if (xml.startsWith("<w:p><w:pPr><w:keepNext")) return xml;
  if (xml.startsWith("<w:p><w:pPr>")) return xml.replace("<w:pPr>", `<w:pPr>${el("w:keepNext")}`);
  return xml.startsWith("<w:p>") ? xml.replace("<w:p>", `<w:p>${el("w:pPr", undefined, el("w:keepNext"))}`) : xml;
}

// ---------------------------------------------------------------------------
// Live TOC field. A model TOC is a run of paragraphs carrying style.tocEntry
// (the editor's generated table of contents). On export we wrap them in a real
// Word `TOC` complex field and each entry's page number in a `PAGEREF` field —
// so the result is a live, F9-refreshable table of contents, not frozen text.

const fldRun = (type: "begin" | "separate" | "end", locked = false): string =>
  el("w:r", undefined, el("w:fldChar", { "w:fldCharType": type, ...(locked ? { "w:fldLock": "true" } : {}) }));
/** The marks and the instruction of a field in the format of its text. Without one Word gives
 *  them that of the paragraph's style, a line of smaller text becomes as tall as that, and so does
 *  the result when Word updates it. */
const shown = ({ hidden: _, ...style }: CharStyle): CharStyle => style;
const marksLike = (rPr: string, xml: string): string => (rPr ? xml.replace(/<w:r>(?=<w:(?:fldChar|instrText)\b)/g, () => `<w:r>${rPr}`) : xml);
const instrRun = (instr: string): string =>
  el("w:r", undefined, el("w:instrText", { "xml:space": "preserve" }, escapeText(instr)));
/** All of a field that is only kept but its result and its end. */
function beginXml(def: FieldDef, ctx: PartCtx): string {
  const data = Array.isArray(def.data) ? def.data : [];
  let n = 0;
  const begin = (): string => {
    const held = data[n++];
    return typeof held === "string" && /^[A-Za-z0-9+/=\s]+$/.test(held)
      ? el("w:r", undefined, el("w:fldChar", { "w:fldCharType": "begin" }, el("w:fldData", { "xml:space": "preserve" }, held)))
      : fldRun("begin", n === 1 && isLockedField(def, ctx));
  };
  // What an add-in says is often JSON, which has braces of its own.
  const inside = /^\s*ADDIN\b/i.test(def.instruction) ? /\{(\s*ADDIN\s[^{}]*)\}/i : undefined;
  const own = begin();
  const code = inside
    ? def.instruction.split(inside).map((part, i) => (i % 2 ? begin() + instrRun(part) + fldRun("end") : part && instrRun(part))).join("")
    : nestedXml(def.instruction);
  return own + code + fldRun("separate");
}
/** An instruction with merge fields in it, which are fields of their own. */
const instrXml = (instr: string): string =>
  splitMergeFields(instr).map((part, i) => (i % 2 ? fldRun("begin") + instrRun(` ${part} `) + fldRun("end") : part && instrRun(part))).join("");

/** An instruction with any fields in it, as a header's is kept: `IF { PAGE } = 1 "" "{ TITLE }"`. */
function nestedXml(instr: string): string {
  let out = "";
  let at = 0;
  for (let from = instr.indexOf("{"); from >= 0; from = instr.indexOf("{", at)) {
    let to = from;
    for (let depth = 0; to < instr.length; to++) {
      if (instr[to] === "{") depth++;
      else if (instr[to] === "}" && --depth === 0) break;
    }
    if (to === instr.length) break; // never closed: a character like any other
    if (from > at) out += instrRun(instr.slice(at, from));
    out += fldRun("begin") + nestedXml(instr.slice(from + 1, to)) + fldRun("end");
    at = to + 1;
  }
  return at < instr.length ? out + instrRun(instr.slice(at)) : out;
}

/** A `PAGEREF <anchor> \h` field whose cached result is `numText` (the page). */
function pagerefFieldXml(anchor: string, numText: string, rPr: string): string {
  return (
    fldRun("begin") +
    instrRun(` PAGEREF ${anchor} \\h `) +
    fldRun("separate") +
    el("w:r", undefined, rPr + (numText.length > 0 ? textEl(numText) : "")) +
    fldRun("end")
  );
}

/** A run without its link to a bookmark of the document. */
function withoutPlace(r: Run): Run {
  if (!r.style.link?.startsWith("#")) return r;
  const { link: _, ...style } = r.style;
  return { ...r, style };
}

const isTocEntry = (b: Block): b is Paragraph => b.kind === "paragraph" && !!b.style.tocEntry;

/** Emit a contiguous run of tocEntry paragraphs as one block-level `TOC` field.
 *  Each entry is "<label><tab><PAGEREF>"; the field's begin/instr/separate ride
 *  the first entry and its end rides the last. The instruction is the preserved
 *  one (so imported TOCs round-trip with their switches), honoring `\h` (wrap
 *  entries as hyperlinks) and `\n` (omit page numbers for levels). Headings get a
 *  bookmark (synthesized if needed) so the PAGEREF resolves. */
function tocFieldXml(entries: Paragraph[], ctx: PartCtx): string {
  const { tocId } = entries[0]!.style.tocEntry!;
  const own = tocId !== undefined ? ctx.tocs?.[tocId]?.instruction : ctx.tocInstruction;
  const instr = own ?? ' TOC \\o "1-3" \\h \\z \\u ';
  const sw = parseTocInstruction(instr);
  const hyperlink = sw.hyperlinks || own === undefined; // default TOC is \h
  return entries
    .map((p, i) => {
      const rPr = p.runs[0] ? rPrXml(p.runs[0].style, ctx) : "";
      const targetId = p.style.tocEntry!.targetId;
      const level = p.style.tocEntry!.level;
      const wantNumber = !inRange(sw.hidePageNumberRange, level);
      const anchor = wantNumber || hyperlink ? ctx.ensureTocBookmark?.(targetId) : undefined;
      let inner = "";
      if (i === 0) inner += fldRun("begin") + instrRun(instr) + fldRun("separate");
      const number = anchor && wantNumber ? el("w:r", undefined, rPr + el("w:tab")) + pagerefFieldXml(anchor, ctx.pageOf?.(targetId) ?? "", rPr) : "";
      // Its link goes around all of the entry. What it was read with is the same, or a second one, which can't be in it.
      inner += hyperlink && anchor ? el("w:hyperlink", { "w:anchor": anchor, "w:history": "1" }, runsXml(p.runs.map(withoutPlace), ctx) + number) : runsXml(p.runs, ctx) + number;
      if (i === entries.length - 1) inner += fldRun("end");
      return el("w:p", undefined, pPrXml(p.style, ctx) + marksLike(rPr, inner));
    })
    .join("");
}

// ---------------------------------------------------------------------------
// Fields whose result is blocks (Document.fields of the kind "custom"): a bibliography of
// Zotero, or what the host works out. The runs say where one begins and ends, and nothing
// beyond that is written into it: whoever it belongs to replaces all that it holds.

type Edge = FormEdge;
/** The beginning or end of a field, among the runs of a paragraph, or all of one. */
const EDGES = new WeakMap<Run, string>();
/** The ends of form fields: a bookmark that ends there has all of the field, as in Word. */
const FORM_ENDS = new WeakSet<Run>();

const edgeRun = (xml: string, sdtPath: string[]): Run => {
  const run: Run = { text: "", style: { ...DEFAULT_CHAR_STYLE, sdtPath } };
  EDGES.set(run, xml);
  return run;
};

/** The content controls that go on from one run to the next. */
function sharedControls(before: Run | undefined, after: Run | undefined): string[] {
  const [a, b] = [before?.style.sdtPath ?? [], after?.style.sdtPath ?? []];
  const differs = a.findIndex((id, i) => b[i] !== id);
  return differs < 0 ? a : a.slice(0, differs);
}

function withEdges(runs: Run[], edges: readonly Edge[] | undefined, ctx: PartCtx): Run[] {
  if (!edges) return runs;
  const out: Run[] = [];
  let [rest, at] = [runs, 0];
  // The end of one field comes before the beginning of the next.
  for (const { offset, xml, end, ofForm, says, controls } of [...edges].sort((a, b) => a.offset - b.offset || Number(!!b.end) - Number(!!a.end))) {
    const [head, behind] = splitRunsAt(rest, offset - at);
    out.push(...head);
    if (says) {
      const [said, tail] = splitRunsAt(behind, says);
      const whole: Run = { text: textOfRuns(said), style: said[0]!.style };
      EDGES.set(whole, xml);
      out.push(whole);
      [rest, at] = [tail, offset + says];
      continue;
    }
    const tail = behind;
    const beside = end ? out.at(-1) : (tail[0] ?? out.at(-1));
    const run = edgeRun(marksLike(beside ? rPrXml(beside.style, ctx) : "", xml), controls ?? sharedControls(out.at(-1), tail[0]));
    if (ofForm) FORM_ENDS.add(run);
    out.push(run);
    [rest, at] = [tail, offset];
  }
  return [...out, ...rest];
}

const lengthOf = (p: Paragraph): number => p.runs.reduce((n, r) => n + r.text.length, 0);

/** Where in a paragraph the first and the last text of a field is. */
function taggedIn(b: Block, id: string): { from: number; to: number } | undefined {
  if (b.kind !== "paragraph") return undefined;
  let found: { from: number; to: number } | undefined;
  let at = 0;
  for (const r of b.runs) {
    const end = at + r.text.length;
    if (r.style.fieldId === id && r.text) found = { from: found?.from ?? at, to: end };
    at = end;
  }
  return found;
}

const TEXT_IN_LIST = ["text-in-foreign-list", "Text that somebody wrote inside a reference list of Zotero, Mendeley, EndNote or another program was saved in that list. The program will replace it when it next refreshes the list."] as const;

function regionEdges(blocks: readonly Block[], ctx: PartCtx): Map<Block, Edge[]> {
  const out = new Map<Block, Edge[]>();
  const put = (b: Block, edge: Edge): void => void out.set(b, [...(out.get(b) ?? []), edge]);
  const isEmpty = (b: Block | undefined): boolean => b?.kind === "paragraph" && isEmptyParagraph(b) && !b.style.tocEntry;
  const ids = new Set(blocks.flatMap((b) => [b.fieldId, ...(b.kind === "paragraph" ? b.runs.map((r) => r.style.fieldId) : [])]));
  for (const id of ids) {
    const def = id !== undefined ? ctx.fields?.[id] : undefined;
    if (id === undefined || def?.kind !== "custom") continue;
    const host = isHostField(def.instruction);
    const begins = beginXml(def, ctx);
    const ends = fldRun("end");
    const tagged = blocks.map((b) => taggedIn(b, id));
    /** From `from` in one block to `to` in another, or from and to the paragraphs beside them if it was so. */
    const around = (first: number, last: number, from: number, to: number): void => {
      const [a, z, before, after] = [blocks[first]!, blocks[last]!, blocks[first - 1], blocks[last + 1]];
      if (def.startsBefore && from === 0 && before?.kind === "paragraph" && !before.style.tocEntry) put(before, { offset: lengthOf(before), xml: begins });
      else put(a, { offset: from, xml: begins });
      if (def.endsAfter && (z.kind !== "paragraph" || to === lengthOf(z)) && after?.kind === "paragraph" && !after.style.tocEntry) put(after, { offset: 0, xml: ends, end: true });
      else put(z, { offset: to, xml: ends, end: true });
    };
    // A picture or a table is all in the field.
    const holds = blocks.map((b, i) => !!tagged[i] || (b.fieldId === id && b.kind !== "paragraph"));
    if (!holds.some(Boolean)) {
      for (let i = 0; i < blocks.length; i++) {
        if (blocks[i]!.fieldId !== id) continue;
        const first = i;
        while (blocks[i + 1]?.fieldId === id) i++;
        const [a, z] = [blocks[first]!, blocks[i]!];
        if (host) {
          around(first, i, 0, z.kind === "paragraph" ? lengthOf(z) : 0);
          continue;
        }
        // Earlier versions kept only which paragraph it was in.
        const at = first === i && a.kind === "paragraph" ? placeOf(def, a) : undefined;
        if (!at) continue;
        put(a, { offset: at.from, xml: begins });
        put(a, { offset: at.to, xml: ends, end: true });
      }
      continue;
    }
    for (let i = holds.indexOf(true); i >= 0; i = host ? holds.indexOf(true, i + 1) : -1) {
      let first = i;
      for (let next = i + 1; next < blocks.length; next++) {
        if (holds[next]) i = next;
        else if (!isEmpty(blocks[next])) {
          // What somebody wrote among the entries is in it, as in Word. Ended there, the field would
          // leave the entries after it behind, and they would be there twice once it is updated.
          const more = host ? -1 : holds.indexOf(true, next);
          if (more < 0 || blocks[i]!.fieldId !== id || blocks[more]!.fieldId !== id) break;
          i = next = more;
        }
      }
      let last = i;
      while (def.startsBefore && blocks[first - 1]?.fieldId === id && isEmpty(blocks[first - 1])) first--;
      while (blocks[last + 1]?.fieldId === id && isEmpty(blocks[last + 1])) last++;
      const [a, z] = [blocks[first]!, blocks[last]!];
      if ([a, z].some(isTocEntry)) continue;
      const from = tagged[first]?.from ?? 0;
      const to = tagged[last]?.to ?? 0;
      const own = (b: Block, k: number): boolean => {
        if (b.kind !== "paragraph") return b.fieldId !== id;
        let at = 0;
        return b.runs.some((r) => {
          const start = at;
          at += r.text.length;
          return r.style.fieldId !== id && /\S/.test(r.text) && (k > first || start >= from) && (k < last || at <= to);
        });
      };
      if (isAddinField(def) && blocks.slice(first, last + 1).some((b, k) => own(b, first + k))) ctx.warn(...TEXT_IN_LIST);
      around(first, last, from, to);
    }
  }
  // A form field is within the others: it ends before them, and begins after them.
  for (const [b, edges] of formEdges(blocks, (id) => formById(id, ctx), (style) => rPrXml(style, ctx), (text) => ctx.warn("form-field-text", text), (p) => suggestedAt(p, ctx))) {
    out.set(b, [...edges.filter((e) => e.end), ...(out.get(b) ?? []), ...edges.filter((e) => !e.end)]);
  }
  return out;
}

/** The bookmarks around added and deleted text (review/ooxml/exportReview.ts). Only their starts have a name. */
const OURS = new WeakMap<PartCtx["bookmarksByBlock"], Set<number>>();
function textMarks({ bookmarksByBlock: all }: PartCtx): Set<number> {
  let ours = OURS.get(all);
  if (!ours) OURS.set(all, (ours = new Set([...all.values()].flat().filter((m) => isTextMark(m.name)).map((m) => m.id))));
  return ours;
}
const suggestedAt = (p: Paragraph, ctx: PartCtx): number[] =>
  (ctx.bookmarksByBlock.get(p.id) ?? []).filter((m) => textMarks(ctx).has(m.id)).map((m) => m.offset);

const FORMS = new WeakMap<SdtProps, { form: Form | undefined }>();
function formById(id: string, ctx: PartCtx): Form | undefined {
  const props = ctx.sdts[id];
  if (!props || !isFormField(props)) return undefined;
  let known = FORMS.get(props);
  if (!known) FORMS.set(props, (known = { form: formOf(props) }));
  return known.form;
}

/** Without the controls that are written as fields. */
function withoutForms(runs: Run[], ctx: PartCtx): Run[] {
  return runs.map((r) => {
    const { sdtPath } = r.style;
    if (!sdtPath?.some((id) => formById(id, ctx))) return r;
    return { ...r, style: { ...r.style, sdtPath: normSdtPath(sdtPath.filter((id) => !formById(id, ctx))) } };
  });
}

/** The place of a citation of Zotero, Mendeley or EndNote of which only the paragraph is
 *  known: the code of the field says what it showed. */
function placeOf(def: FieldDef, p: Paragraph): { from: number; to: number } | undefined {
  const plain = (xml: string): string => xml.replace(/<[^>]*>/g, "").replace(/&(lt|gt|quot|apos|amp);/g, (_, e: string) => ({ lt: "<", gt: ">", quot: '"', apos: "'", amp: "&" })[e]!);
  let shown: unknown = /<DisplayText>(.*?)<\/DisplayText>/s.exec(def.instruction)?.[1];
  if (typeof shown === "string") shown = plain(shown);
  else {
    try {
      const said = JSON.parse(def.instruction.slice(def.instruction.indexOf("{"), def.instruction.lastIndexOf("}") + 1)) as { properties?: { plainCitation?: unknown }; mendeley?: { plainTextFormattedCitation?: unknown } } | null;
      shown = said?.properties?.plainCitation ?? said?.mendeley?.plainTextFormattedCitation;
    } catch {
      return undefined;
    }
  }
  // A number alone could be any number.
  if (typeof shown !== "string" || !/[^\p{L}\p{N}]/u.test(shown.trim())) return undefined;
  const text = textOfRuns(p.runs);
  const from = text.indexOf(shown);
  return from >= 0 && text.indexOf(shown, from + 1) < 0 ? { from, to: from + shown.length } : undefined;
}

/** Insert `frag` immediately after the paragraph's w:pPr (before its first run),
 *  so field begin/instr/separate lead the paragraph content. */
function injectAfterPPr(pXml: string, frag: string): string {
  const at = pXml.indexOf("</w:pPr>");
  if (at >= 0) return pXml.slice(0, at + 8) + frag + pXml.slice(at + 8);
  const m = pXml.match(/<w:p(?:\s[^>]*)?>/);
  if (m) { const i = m.index! + m[0].length; return pXml.slice(0, i) + frag + pXml.slice(i); }
  return frag + pXml;
}

/** Insert `frag` just before the paragraph's closing tag, so the field end is the
 *  paragraph's last run. */
function injectBeforePClose(pXml: string, frag: string): string {
  const at = pXml.lastIndexOf("</w:p>");
  return at >= 0 ? pXml.slice(0, at) + frag + pXml.slice(at) : pXml + frag;
}

/** A paragraph with a picture or shape that the text flows around, or that lies behind or in
 *  front of it; undefined for one in the line. It stands where the file said, or else where the
 *  model says: at the side of its paragraph, or so far from it, z-order included (#217). A
 *  centered square one floats with text on both sides, as here (#232). */
function anchorXml(b: ImageBlock | ShapeBlock, name: string, idAttrs: Record<string, string>, graphic: string, ctx: PartCtx): string | undefined {
  const a = b.anchor;
  const read = anchorAsRead(b);
  if (!read && !a && b.wrap !== "square") return undefined;
  // relativeHeight is an unsigned int in OOXML; clamp the (possibly
  // negative, from repeated "send to back") z into the valid range.
  const z = a || !read ? { relativeHeight: Math.max(0, Math.round(a?.z ?? 0)) } : {};
  const attrs = read
    ? { ...read.attributes, ...idAttrs, ...z }
    : { ...idAttrs, distT: 0, distB: 0, distL: a ? 0 : 45720, distR: a ? 0 : 45720, simplePos: 0, ...z, behindDoc: a?.behind ? 1 : 0, locked: 0, layoutInCell: 1, allowOverlap: 1 };
  const kept = read ? els(read, "wp:effectExtent").concat(children(read).filter((c) => c.tagName.startsWith("wp:wrap"))) : undefined;
  const places = read && children(read).filter((c) => !kept!.includes(c));
  const xml = (nodes: XmlNode[]): string => nodes.map((n) => xmlOf(n, DRAWING_NS) ?? "").join("");
  const place = places
    ? xml(places)
    : el("wp:simplePos", { x: 0, y: 0 }) +
      el("wp:positionH", { relativeFrom: a?.relFromH ?? "margin" }, a ? el("wp:posOffset", undefined, String(pxToEmu(a.offsetXPx))) : el("wp:align", undefined, b.align)) +
      el("wp:positionV", { relativeFrom: a?.relFromV ?? "paragraph" }, el("wp:posOffset", undefined, String(pxToEmu(a?.offsetYPx ?? 0))));
  const anchor = el(
    "wp:anchor",
    attrs,
    place +
      el("wp:extent", { cx: pxToEmu(b.widthPx), cy: pxToEmu(b.heightPx) }) +
      (kept ? xml(kept) : a ? el("wp:wrapNone") : el("wp:wrapSquare", { wrapText: "bothSides" })) +
      el("wp:docPr", { id: ctx.nextId(), name, ...(b.alt ? { descr: b.alt } : {}) }) +
      graphic,
  );
  return el("w:p", undefined, el("w:r", undefined, el("w:drawing", undefined, anchor)));
}

/** Whether it is written by `anchorXml`. */
const floats = (b: Block | undefined): boolean => (b?.kind === "image" || b?.kind === "shape") && (!!b.anchor || b.wrap === "square" || anchorAsRead(b) !== undefined);

function imageParagraphXml(own: Extract<Block, { kind: "image" }>, ctx: PartCtx): string {
  const scale = own.anchor || ctx.cellRoomPx === undefined ? 1 : Math.min(1, ctx.cellRoomPx / Math.max(1, own.widthPx));
  const img = scale < 1 ? { ...own, widthPx: own.widthPx * scale, heightPx: own.heightPx * scale } : own;
  // Linked ("Link to File") image: no packed bytes — re-emit the external URL as
  // a TargetMode="External" rel referenced by a:blip r:link (see r:embed below).
  let relId: string;
  if (img.externalSrc) {
    relId = ctx.rels.add(REL.image, img.externalSrc, /* external */ true);
  } else {
    const target = ctx.media.resolve(img.src);
    if (!target) {
      ctx.warn("image-unresolved", img.src);
      return el("w:p");
    }
    relId = ctx.rels.add(REL.image, target);
  }
  const blipAttr = img.externalSrc ? { "r:link": relId } : { "r:embed": relId };
  // wp14:anchorId/editId go on the wp:anchor|wp:inline container; only one of the two
  // paths below runs per image, so computing (and de-dup-marking) once is correct.
  const idAttrs = drawingIdAttrs(img.drawingId, ctx);
  const cx = pxToEmu(img.widthPx);
  const cy = pxToEmu(img.heightPx);
  // a:xfrm@rot — clockwise rotation in 60000ths of a degree (normalized to 0..360),
  // on the pic's spPr transform. Mirrors the shape rotation emit. Omitted for none.
  const xfrmAttrs = img.rotation ? { rot: Math.round(((img.rotation % 360) + 360) % 360 * 60000) } : undefined;
  // a:srcRect crop (insets as 1/1000 of a percent); omitted when there's no crop.
  const pct = (frac: number): number => Math.round(frac * 100000);
  const srcRect = img.crop
    ? el("a:srcRect", { l: pct(img.crop.left), t: pct(img.crop.top), r: pct(img.crop.right), b: pct(img.crop.bottom) })
    : "";
  const graphic = el(
    "a:graphic",
    undefined,
    el(
      "a:graphicData",
      { uri: "http://schemas.openxmlformats.org/drawingml/2006/picture" },
      el(
        "pic:pic",
        undefined,
        el(
          "pic:nvPicPr",
          undefined,
          el("pic:cNvPr", { id: 0, name: "image" }) + el("pic:cNvPicPr"),
        ) +
          el("pic:blipFill", undefined, el("a:blip", blipAttr) + srcRect + el("a:stretch", undefined, el("a:fillRect"))) +
          el(
            "pic:spPr",
            undefined,
            el("a:xfrm", xfrmAttrs, el("a:off", { x: 0, y: 0 }) + el("a:ext", { cx, cy })) +
              el("a:prstGeom", { prst: "rect" }, el("a:avLst")),
          ),
      ),
    ),
  );

  const floating = anchorXml(img, "image", idAttrs, graphic, ctx);
  if (floating) return floating;

  const drawing = el(
    "w:drawing",
    undefined,
    el(
      "wp:inline",
      { ...idAttrs, distT: 0, distB: 0, distL: 0, distR: 0 },
      el("wp:extent", { cx, cy }) + effectXml(img) + el("wp:docPr", { id: ctx.nextId(), name: "image", ...(img.alt ? { descr: img.alt } : {}) }) + graphic,
    ),
  );
  const align = img.align === "center" ? "center" : img.align === "right" ? "right" : "left";
  return objectParagraphXml(img.spacing, align, drawing);
}

/** EMU per point — a:ln@w (outline width) is in EMU. */
const EMU_PER_PT = 12700;

/** The path coordinate space a custom geometry is emitted in (a:path@w/@h). The
 *  model stores normalized 0–1 fractions of the box; scaling by a fixed unit keeps
 *  the emitted points box-size-independent and round-trips cleanly (import divides
 *  the point coords by the path @w/@h back to fractions). */
const CUSTOM_PATH_UNIT = 100000;

/** A custom-geometry (a:custGeom) body from a normalized ShapePath — the a:pathLst /
 *  a:path with a:moveTo / a:lnTo / a:cubicBezTo / a:close commands. Points are scaled
 *  from the 0–1 model coords into the CUSTOM_PATH_UNIT design space. */
function custGeomXml(path: import("@cw/shared").ShapePath): string {
  const pt = (x: number, y: number): string =>
    el("a:pt", { x: Math.round(x * CUSTOM_PATH_UNIT), y: Math.round(y * CUSTOM_PATH_UNIT) });
  const segs = path.segments
    .map((seg) => {
      switch (seg.type) {
        case "moveTo": return el("a:moveTo", undefined, pt(seg.x, seg.y));
        case "lineTo": return el("a:lnTo", undefined, pt(seg.x, seg.y));
        case "cubicBezierTo": return el("a:cubicBezTo", undefined, pt(seg.x1, seg.y1) + pt(seg.x2, seg.y2) + pt(seg.x, seg.y));
        case "close": return el("a:close");
      }
    })
    .join("");
  return el(
    "a:custGeom",
    undefined,
    el("a:avLst") + el("a:gdLst") + el("a:ahLst") + el("a:cxnLst") +
      el("a:rect", { l: 0, t: 0, r: CUSTOM_PATH_UNIT, b: CUSTOM_PATH_UNIT }) +
      el("a:pathLst", undefined, el("a:path", { w: CUSTOM_PATH_UNIT, h: CUSTOM_PATH_UNIT }, segs)),
  );
}

const WPS_URI = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
const WPG_URI = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup";

const TEXT_ANCHORS = new Set(["t", "ctr", "b", "just", "dist"]);

/** The margins and vertical place of a text box, as they came. A side the model doesn't say is left
 *  to Word; a box made here stands in the middle. */
function bodyPrAttrs(text: ShapeTextBody | undefined): Record<string, string | number> {
  const attrs: Record<string, string | number> = { rot: 0 };
  const sides = [["lIns", text?.insetsPx?.left], ["tIns", text?.insetsPx?.top], ["rIns", text?.insetsPx?.right], ["bIns", text?.insetsPx?.bottom]] as const;
  for (const [name, px] of sides) if (typeof px === "number" && Number.isFinite(px)) attrs[name] = Math.max(-20_116_800, Math.min(20_116_800, pxToEmu(px)));
  attrs.anchor = text?.anchor && TEXT_ANCHORS.has(text.anchor) ? text.anchor : "ctr";
  return attrs;
}

/** The handles of each preset and their usual values, in the order of the standard's
 *  presetShapeDefinitions.xml. */
const HANDLES: Record<ShapePreset, [name: string, usual: number][]> = {
  rect: [], ellipse: [], diamond: [], line: [],
  roundRect: [["adj", 16667]],
  triangle: [["adj", 50000]],
  parallelogram: [["adj", 25000]],
  trapezoid: [["adj", 25000]],
  hexagon: [["adj", 25000], ["vf", 115470]],
  pentagon: [["hf", 105146], ["vf", 110557]],
  star5: [["adj", 19098], ["hf", 105146], ["vf", 110557]],
  rightArrow: [["adj1", 50000], ["adj2", 50000]],
  leftArrow: [["adj1", 50000], ["adj2", 50000]],
  upArrow: [["adj1", 50000], ["adj2", 50000]],
  downArrow: [["adj1", 50000], ["adj2", 50000]],
};

/** a:avLst: every handle of the preset in order, or none. Word can't open a file with any other
 *  list, so what isn't a handle of the preset, or of a preset we don't know, stays out. */
function handlesXml({ preset, adjust }: ShapeBlock["geometry"]): string {
  const handles = Object.hasOwn(HANDLES, preset) ? HANDLES[preset] : [];
  const said = ([name]: [string, number]): boolean => Number.isFinite(adjust?.[name]);
  return el("a:avLst", undefined, handles.some(said) ? handles.map((h) => el("a:gd", { name: h[0], fmla: `val ${Math.round(said(h) ? adjust![h[0]]! : h[1])}` })).join("") : "");
}

/** One DrawingML preset shape as a `wps:wsp` with an explicit a:xfrm (a:off/a:ext in
 *  EMU): the shape geometry (a:prstGeom + a:avLst), fill (a:solidFill/a:noFill),
 *  outline (a:ln + a:prstDash) and an optional wps:txbx text body. Used for a
 *  top-level shape (off 0,0) and for a group member (its child-space rect). */
function wspXml(
  shape: Extract<Block, { kind: "shape" }> | ShapeGroupChild["shape"],
  ctx: PartCtx,
  offX: number,
  offY: number,
  extCx: number,
  extCy: number,
): string {
  // Fill: solid → a:solidFill, or the gradient it stands for; explicit none → a:noFill; absent → omit (default).
  let fillXml = "";
  if (shape.fill) {
    fillXml = "none" in shape.fill ? el("a:noFill") : (gradientXml(shape.fill.gradient) ?? el("a:solidFill", undefined, el("a:srgbClr", { val: hex(shape.fill.color) })));
  }
  // Outline: a:ln with a width + solidFill + an optional a:prstDash; explicit none →
  // a:noFill inside a:ln; absent → omit (default). w (EMU) rounds the point width.
  let lnXml = "";
  if (shape.stroke) {
    if ("none" in shape.stroke) {
      lnXml = el("a:ln", undefined, el("a:noFill"));
    } else {
      // a:ln children are an ordered sequence: fill, then a:prstDash.
      const dashXml = shape.stroke.dash ? el("a:prstDash", { val: shape.stroke.dash }) : "";
      lnXml = el(
        "a:ln",
        { w: Math.round(shape.stroke.widthPt * EMU_PER_PT) },
        el("a:solidFill", undefined, el("a:srgbClr", { val: hex(shape.stroke.color) })) + dashXml,
      );
    }
  }

  // a:xfrm@rot — clockwise rotation in 60000ths of a degree (normalized to 0..360).
  const xfrmAttrs = shape.rotation ? { rot: Math.round(((((shape.rotation % 360) + 360) % 360)) * 60000) } : undefined;
  // Geometry: a freeform a:custGeom when a custom path is present (PR 7, issue #220),
  // else the preset a:prstGeom + its a:avLst adjust guides.
  const geomXml = shape.geometry.custom
    ? custGeomXml(shape.geometry.custom)
    : el("a:prstGeom", { prst: shape.geometry.preset }, handlesXml(shape.geometry));
  const spPr = el(
    "wps:spPr",
    undefined,
    el("a:xfrm", xfrmAttrs, el("a:off", { x: offX, y: offY }) + el("a:ext", { cx: extCx, cy: extCy })) +
      geomXml +
      fillXml +
      lnXml,
  );
  // Text box body: wps:txbx → w:txbxContent, reusing the block/paragraph emitter
  // (like a table cell). Per CT_WordprocessingShape, txbx precedes bodyPr. Emit an
  // empty w:p when the body has no blocks (w:txbxContent requires a paragraph).
  let txbxXml = "";
  if (shape.text) {
    const inner = shape.text.blocks.length > 0 ? emitBlocks(shape.text.blocks, 0, ctx) : el("w:p");
    txbxXml = el("wps:txbx", undefined, el("w:txbxContent", undefined, inner));
  }
  return el(
    "wps:wsp",
    undefined,
    el("wps:cNvPr", { id: ctx.nextId(), name: "Shape", ...(shape.alt ? { descr: shape.alt } : {}) }) +
      el("wps:cNvSpPr") +
      spPr +
      txbxXml +
      el("wps:bodyPr", bodyPrAttrs(shape.text)),
  );
}

/** A group member: a nested group (its own `wpg:grpSp`) when it carries children,
 *  otherwise a leaf `wps:wsp`. Positioned by its child-space rect (a:off = x/y,
 *  a:ext = the child's widthPx/heightPx). */
function groupChildXml(child: ShapeGroupChild, ctx: PartCtx): string {
  const s = child.shape;
  const offX = pxToEmu(child.xPx);
  const offY = pxToEmu(child.yPx);
  const cx = pxToEmu(s.widthPx);
  const cy = pxToEmu(s.heightPx);
  if (s.group) return groupShapeXml("wpg:grpSp", s, s.group, ctx, offX, offY, cx, cy);
  return wspXml(s, ctx, offX, offY, cx, cy);
}

/** A grouped-shapes container (`wpg:wgp` at the top level, `wpg:grpSp` when nested):
 *  the non-visual props, the group transform (a:xfrm off/ext + a:chOff/a:chExt child
 *  coordinate space) and the member drawings. Mirrors CT_WordprocessingGroup. */
function groupShapeXml(
  tag: "wpg:wgp" | "wpg:grpSp",
  shape: Extract<Block, { kind: "shape" }> | ShapeGroupChild["shape"],
  group: ShapeGroup,
  ctx: PartCtx,
  offX: number,
  offY: number,
  extCx: number,
  extCy: number,
): string {
  const rotAttrs = shape.rotation ? { rot: Math.round(((((shape.rotation % 360) + 360) % 360)) * 60000) } : undefined;
  const grpSpPr = el(
    "wpg:grpSpPr",
    undefined,
    el(
      "a:xfrm",
      rotAttrs,
      el("a:off", { x: offX, y: offY }) +
        el("a:ext", { cx: extCx, cy: extCy }) +
        el("a:chOff", { x: pxToEmu(group.childOffsetXPx), y: pxToEmu(group.childOffsetYPx) }) +
        el("a:chExt", { cx: pxToEmu(group.childExtentXPx), cy: pxToEmu(group.childExtentYPx) }),
    ),
  );
  const children = group.children.map((c) => groupChildXml(c, ctx)).join("");
  return el(
    tag,
    undefined,
    el("wpg:cNvPr", { id: ctx.nextId(), name: "Group" }) +
      el("wpg:cNvGrpSpPr") +
      grpSpPr +
      children,
  );
}

/** A drawing shape as a paragraph: reuse the image wp:inline wrapper + drawingId
 *  plumbing, swapping the graphic payload for a bare DrawingML wps:wsp — or, for a
 *  group (ShapeBlock.group), a wpg:wgp of member shapes (no mc:AlternateContent /
 *  VML — modern Word reads it and it validates against the OOXML schema). The
 *  inline / wp:anchor float / wp:wrapSquare wrapping is identical for a leaf shape
 *  and a group, so the positioning code below is shared. */
function shapeParagraphXml(shape: Extract<Block, { kind: "shape" }>, ctx: PartCtx): string {
  const idAttrs = drawingIdAttrs(shape.drawingId, ctx);
  const cx = pxToEmu(shape.widthPx);
  const cy = pxToEmu(shape.heightPx);

  // The graphic payload: a group (wpg:wgp) or a single shape (wps:wsp). Its own
  // a:xfrm carries the rotation; the outer wp:anchor/inline carries the position.
  const payload = shape.group
    ? groupShapeXml("wpg:wgp", shape, shape.group, ctx, 0, 0, cx, cy)
    : wspXml(shape, ctx, 0, 0, cx, cy);
  const graphic = el(
    "a:graphic",
    undefined,
    el("a:graphicData", { uri: shape.group ? WPG_URI : WPS_URI }, payload),
  );
  const floating = anchorXml(shape, "Shape", idAttrs, graphic, ctx);
  if (floating) return floating;

  const drawing = el(
    "w:drawing",
    undefined,
    el(
      "wp:inline",
      { ...idAttrs, distT: 0, distB: 0, distL: 0, distR: 0 },
      el("wp:extent", { cx, cy }) + effectXml(shape) + el("wp:docPr", { id: ctx.nextId(), name: "Shape", ...(shape.alt ? { descr: shape.alt } : {}) }) + graphic,
    ),
  );
  return objectParagraphXml(shape.spacing, shape.align === "center" || shape.align === "right" ? shape.align : "left", drawing);
}

/** A header or footer with nothing in it. */
const NO_BAND: Block[] = [{ kind: "paragraph", id: "empty-band", revision: 0, runs: [{ text: "", style: DEFAULT_CHAR_STYLE }], style: DEFAULT_PARA_STYLE }];

/** Band reference + part registration callback: returns the relationship id. With
 *  `watermarked`, the part gets the watermark, in the size for that section. */
export type AddBandPart = (blocks: Block[], kind: "header" | "footer", section: SectionProps, watermarked: boolean) => string;

/** w:pgBorders — page border box. style maps 1:1 to OOXML @w:val; w:space is in
 *  points (clamped 0-31 per the schema). */
function pgBordersXml(b: import("@cw/shared").PageBorders): string {
  const edge = (name: string, e: import("@cw/shared").PageBorderEdge | undefined): string => {
    if (!e || e.style === "none") return "";
    const spacePt = Math.min(31, Math.max(0, Math.round((e.spacePx ?? PAGE_BORDER_DEFAULT_SPACE) * (72 / 96))));
    return el("w:" + name, {
      "w:val": e.style,
      "w:sz": pxToEighthPoints(e.widthPx),
      "w:space": spacePt,
      "w:color": e.color === "auto" ? "auto" : hex(e.color),
    });
  };
  const inner = edge("top", b.top) + edge("left", b.left) + edge("bottom", b.bottom) + edge("right", b.right);
  return el("w:pgBorders", { "w:offsetFrom": b.offsetFrom ?? "page" }, inner);
}

/** w:lnNumType — line numbering. countBy/start are plain counts; distance is in
 *  twips (px→twips); only set attributes are emitted. */
function lnNumTypeXml(ln: import("@cw/shared").LineNumbering): string {
  const attrs: Record<string, string | number> = {};
  if (ln.countBy !== undefined) attrs["w:countBy"] = ln.countBy;
  if (ln.start !== undefined) attrs["w:start"] = ln.start;
  if (ln.distancePx !== undefined) attrs["w:distance"] = pxToTwips(ln.distancePx);
  if (ln.restart !== undefined) attrs["w:restart"] = ln.restart;
  return el("w:lnNumType", attrs);
}

export function sectPrXml(
  s: SectionProps,
  ctx: PartCtx,
  addBand: AddBandPart,
  isBody: boolean,
  breakType: import("@cw/shared").SectionBreakType = "nextPage",
): string {
  const c: string[] = [];
  // Header/footer references (default/first/even).
  const band = (blocks: Block[] | undefined, kind: "header" | "footer", type: string): void => {
    if (!blocks) return;
    const marked = ctx.watermark && kind === "header" && !(type === "first" && ctx.watermark.notOnFirst);
    // Nothing in it, and no section before that has one: what taking back a new header leaves.
    if (blocks.length === 0 && type === "default" && !marked && !ctx.bandRefs?.has(kind + type)) return;
    const id = addBand(blocks, kind, s, !!marked);
    // One that is the previous section's is left out: Word calls it "linked to previous",
    // and would make a copy of a part that is named twice.
    if (ctx.bandRefs?.get(kind + type) === id) return;
    ctx.bandRefs?.set(kind + type, id);
    c.push(el(`w:${kind}Reference`, { "w:type": type, "r:id": id }));
  };
  band(s.header, "header", "default");
  band(s.headerFirst, "header", "first");
  band(s.headerEven, "header", "even");
  band(s.footer, "footer", "default");
  band(s.footerFirst, "footer", "first");
  band(s.footerEven, "footer", "even");
  if (s.headerFirst || s.footerFirst) c.push(el("w:titlePg"));

  if (s.pageWidthPx !== undefined && s.pageHeightPx !== undefined) {
    // Dimensions are stored already-oriented (landscape = w > h); w:orient is
    // informational (the importer reads w:w/w:h literally), but Word expects it.
    const pgSz: Record<string, string | number> = {
      "w:w": pxToTwips(s.pageWidthPx),
      "w:h": pxToTwips(s.pageHeightPx),
    };
    if (s.pageWidthPx > s.pageHeightPx) pgSz["w:orient"] = "landscape";
    c.push(el("w:pgSz", pgSz));
  }
  if (s.marginPx) {
    const m = s.marginPx;
    // Real header/footer band distances (round-trips w:header/w:footer); 720
    // twips is Word's default when a section never set them.
    c.push(el("w:pgMar", {
      "w:top": pxToTwips(m.top), "w:right": pxToTwips(m.right),
      "w:bottom": pxToTwips(m.bottom), "w:left": pxToTwips(m.left),
      "w:header": s.headerDistancePx !== undefined ? pxToTwips(s.headerDistancePx) : 720,
      "w:footer": s.footerDistancePx !== undefined ? pxToTwips(s.footerDistancePx) : 720,
      "w:gutter": /w:gutter="(\d+)"/.exec(carriedXml(s.carried, "pgMar")[0] ?? "")?.[1] ?? 0,
    }));
  }
  if (s.columns && s.columns.count > 1) {
    const cols = s.columns;
    const attrs: Record<string, string | number> = { "w:num": cols.count, "w:space": pxToTwips(cols.gapPx) };
    if (cols.sep) attrs["w:sep"] = "1";
    if (cols.cols && cols.cols.length === cols.count) {
      // Explicit per-column widths → w:equalWidth="0" + a w:col per column.
      attrs["w:equalWidth"] = "0";
      const inner = cols.cols
        .map((col) => el("w:col", { "w:w": pxToTwips(col.widthPx), "w:space": pxToTwips(col.spaceAfterPx) }))
        .join("");
      c.push(el("w:cols", attrs, inner));
    } else {
      c.push(el("w:cols", attrs));
    }
  }
  if (s.pageBorders) c.push(pgBordersXml(s.pageBorders));
  const carried = carriedXml(s.carried, "sectPr");
  const own = { ...(s.pageNumberFormat ? { fmt: PAGE_NUMBER_FORMATS[s.pageNumberFormat] } : {}), ...(s.pageNumberStart !== undefined ? { start: Math.round(s.pageNumberStart) } : {}) };
  if (Object.keys(own).length > 0) {
    const at = carried.findIndex((x) => x.startsWith("<w:pgNumType"));
    let numbers = at >= 0 ? carried.splice(at, 1)[0]! : "<w:pgNumType/>";
    for (const [name, value] of Object.entries(own)) numbers = numbers.replace(new RegExp(` w:${name}="[^"]*"`), "").replace("<w:pgNumType", `<w:pgNumType w:${name}="${value}"`);
    c.push(numbers);
  }
  c.push(...carried);
  // Word counts them i, ii, iii if the section doesn't say it: it reads no format in the settings.
  // A file that came without one keeps its look.
  if (ctx.ownEndnotes && !carried.some((x) => x.startsWith("<w:endnotePr"))) c.push(el("w:endnotePr", undefined, el("w:numFmt", { "w:val": "decimal" })));
  if (s.lineNumbering) c.push(lnNumTypeXml(s.lineNumbering));
  // A non-body sectPr (on a paragraph) always carries its break type. The body
  // sectPr omits w:type for the default (nextPage) but emits an even/odd parity
  // start when the final section requests one.
  const column = c.findIndex((x) => x.startsWith("<w:type"));
  const nextColumn = column >= 0 ? c.splice(column, 1) : [];
  if (breakType === "nextPage" && nextColumn.length > 0) c.push(...nextColumn);
  else if (!isBody || breakType !== "nextPage") c.push(el("w:type", { "w:val": breakType }));
  // Word enforces CT_SectPr's xsd:sequence — the pushes above group header/footer
  // refs, sizing, borders and w:type by concern; sort to the schema order before
  // emitting (w:type precedes w:pgSz, w:titlePg trails w:cols, …) (issue #180).
  return el("w:sectPr", undefined, orderChildren(c, SECTPR_ORDER).join(""));
}

export interface BuildResult {
  xml: string;
}

export function buildDocumentXml(
  blocks: Block[],
  section: SectionProps,
  ctx: PartCtx,
  addBand: AddBandPart,
): string {
  // Word takes what a section leaves out from the one before it, the model from the last
  // one: each says in full what it has, an empty header or footer included.
  const ended: SectionProps[] = [];
  const inFull = (s: SectionProps): SectionProps => {
    const full = soundSection(s);
    for (const kind of ["header", "footer"] as const) {
      if (!full[kind]?.length) {
        if (ended.some((e) => e[kind])) full[kind] = NO_BAND;
        else delete full[kind];
      }
      if (!full[`${kind}Even`] && ((ctx.evenAndOdd && full[kind]) || ended.some((e) => e[`${kind}Even`]))) full[`${kind}Even`] = full[kind] ?? NO_BAND;
      if (!full[`${kind}First`] && (full.headerFirst || full.footerFirst) && (full[kind] || ended.some((e) => e[`${kind}First`]))) full[`${kind}First`] = full[kind] ?? NO_BAND;
    }
    if (ctx.watermark) {
      full.header ??= NO_BAND;
      if (full.footerFirst) full.headerFirst ??= full.header;
      if (ctx.watermark.even) full.headerEven ??= full.header;
    }
    ended.push(full);
    return full;
  };
  ctx = {
    ...ctx,
    bandRefs: new Map(),
    sectPr: ({ type, props }) => {
      const own = effectiveSection(section, props);
      return sectPrXml(inFull(props.carried ? { ...own, carried: props.carried } : own), ctx, addBand, false, type);
    },
  };
  // Word gives an empty paragraph no room if a continuous section comes after it. Here it has
  // a line, and has one there too if the break is in a paragraph of its own.
  const breaks = blocks.flatMap((b) => (b.kind === "paragraph" && b.style.sectionBreak ? [b.style.sectionBreak.type] : []));
  let at = 0;
  const written = blocks.flatMap((b, i): Block[] => {
    if (b.kind !== "paragraph" || !b.style.sectionBreak) return [b];
    const next = breaks[++at] ?? section.breakType;
    const before = blocks[i - 1];
    const alone = b.style.carried?.[HOLDS] ? b.style.carried[HOLDS] === "folded" : before?.kind === "paragraph" && !before.style.sectionBreak;
    if (next !== "continuous" || !alone || !isEmptyParagraph(b) || b.sdtPath || b.fieldId || b.style.tocEntry) return [b];
    const { sectionBreak, ...style } = b.style;
    return [{ ...b, style }, { kind: "paragraph", id: `${b.id}-break`, revision: 0, runs: [], style: { align: "left", lineHeight: 1, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0, sectionBreak } }];
  });
  const body = emitBlocks(written, 0, ctx) + sectPrXml(inFull(section), ctx, addBand, true, section.breakType ?? "nextPage");
  // w:background is document-global (one element, first child of w:document);
  // read the page color only from the body section. Word needs
  // <w:displayBackgroundShape/> in settings.xml to actually paint it.
  const background =
    section.pageColorHex !== undefined ? el("w:background", { "w:color": hex(section.pageColorHex) }) : "";
  return XML_DECL + el("w:document", WML_NS, background + el("w:body", undefined, body));
}
