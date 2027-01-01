// document.xml / header / footer body walk → IR. Pure: XML text in, IR + warnings out.
//
// Decodes direct formatting only. Style references (w:pStyle, w:rStyle) are
// recorded in the IR unresolved — styles.ts resolves them into effective
// properties during mapping. Everything the parser understands goes into the
// IR; mapToModel decides what the model can hold.

import { carry, CARRY, carryContinued, carryExceptions, carryParagraph, carrySection, xmlOf } from "./carry";
import type { CharStyle, FieldDef, FieldSpec, MathRow, ShapeFill, ShapePath, ShapePathSegment, ShapeTextBody } from "@cw/shared";
import { evaluateIf, FORM_BLANK, isCustomFieldInstruction, isHostField, mergeFieldLabel, pageToken, parseFieldInstruction, parseFieldSpec, splitMergeFields, textOfRuns, actsOnOpening } from "@cw/shared";
import { EMBEDDED_SKIPPED, ImportError, WarningSink } from "./types";
import type {
  BookmarkMarker,
  IRBlock,
  IRDocument,
  IRDrawing,
  IRInline,
  IRParagraph,
  IRRunProps,
  IRSdtProps,
  IRSection,
  IRShapeChild,
  IRShapeGroup,
  IRTable,
  IRTableCell,
  IRTableRow,
  IRWatermark,
} from "./types";
import { decodeBorders, decodeCellMargin, decodeShdFill } from "./borders";
import { bandRefs, decodeLineNumbering, decodeParaProps, decodeRunProps, pageNumberFormat, pageNumberStart } from "./props";
import { decodeTableIndent } from "./styles";
import { BODY, tablePlace } from "./verticalRoom";
import { drawingColor, EMPTY_THEME, gradientFill, type Theme } from "./theme";
import { DRAWING_NS, keepAnchor, parseAnchorProps } from "./anchor";
import { formField, formKind } from "./formFields";
import { attr, children, el, els, findDeep, isOff, numAttr, onOff, parseXml, rootEl, textOf, val, type XmlNode } from "./xml";
import { CITED_ONLY } from "./sources";
import { carriedGrid, tableSize } from "./tableWidth";
import { ommlToMathml } from "../../mathml/fromOmml";
import { isTocBookmark } from "../../export/docx/tocBookmarks";

type Namespaces = ReadonlyMap<string, string>;
/** What a part's first element declares, by prefix. */
const namespacesOf = (root: XmlNode | undefined): Namespaces =>
  new Map(Object.entries(root?.attributes ?? {}).flatMap(([k, v]) => (k.startsWith("xmlns:") && v ? [[k.slice(6), v] as const] : [])));

interface ParseCtx {
  warnings: WarningSink;
  /** Declared for the whole part. */
  namespaces: Namespaces;
  /** In a note, until its number has come. */
  awaitsNumber?: boolean;
  /** Header/footer mode: PAGE / NUMPAGES fields become live {page}/{pages}
   *  tokens (the layout substitutes them per page), and every other field is kept
   *  (keptField). In the body, fields keep their cached result text — a TOC's
   *  "page 5" should stay "5". */
  fieldTokens: boolean;
  /** Content-control registry filled as w:sdt elements are parsed; shared
   *  across body and band parts so ids never collide. */
  sdts: Record<string, IRSdtProps>;
  nextSdt: { n: number };
  /** Ids of the block-level w:sdt ancestors currently open (outer→inner), stamped
   *  onto each block as `sdtPath`. */
  blockSdtStack: string[];
  /** Ids of the inline w:sdt ancestors currently open (outer→inner), snapshotted
   *  onto each run created by `parseRun` as `sdtPath`. */
  inlineSdtStack: string[];
  /** Bookmark names seen between paragraphs (block-level w:bookmarkStart),
   *  attached to the NEXT paragraph. */
  pendingBookmarks: string[];
  /** Bookmark names collected inside the paragraph currently being walked. */
  currentBookmarks: string[] | null;
  /** Block-level bookmark markers, attached at offset 0 of the NEXT paragraph. */
  pendingMarkers: BookmarkMarker[];
  /** Bookmark markers (start/end + offset) inside the paragraph being walked. */
  currentMarkers: BookmarkMarker[] | null;
  /** The body: tables of contents are found, and Word's own fields become the editor's. */
  trackFields: boolean;
  /** The fields of the document, and the TOC that is open. */
  fieldTrack: FieldTrack;
  /** A field the editor doesn't know that goes on in the next paragraph. */
  open?: OpenField | undefined;
  /** A form field that goes on in the next paragraph. */
  openForm?: OpenForm | undefined;
  /** The document has sources, so that a list of them can be made from them. */
  sources?: boolean;
  /** The part, and how many tables were read in it. Not in notes. */
  tables?: { part: string; count: number };
  /** Header mode: watermarks go here instead of among the header's content. */
  watermarks?: IRWatermark[];
}

interface OpenField {
  def: FieldDef;
  /** The paragraphs with parts of its result. */
  among: IRInline[][];
  /** What it holds whole: tables, equations and empty paragraphs. */
  blocks: IRBlock[];
}

/** A field that may turn out to be one of a form. */
interface FormStart {
  begin: XmlNode;
  props: IRRunProps;
  instr: string;
  /** Where its result begins, once its instruction is complete. */
  start?: number;
  /** The content controls it began in. */
  controls: string;
  /** It is in another field that is one object, or in a part of that which isn't shown. */
  within?: "shown" | "hidden" | undefined;
}
interface OpenForm {
  form: FormStart;
  /** The paragraphs with parts of its result, and where they are there. */
  among: { inlines: IRInline[]; from: number }[];
  /** The content controls around its paragraphs. */
  around: string;
  /** There is something among them that a field can't go around here, such as a table. */
  broken?: boolean;
}

/** Follows complex fields across paragraphs: the FieldState below is that of one, but the
 *  result of a TOC has many. */
interface FieldTrack {
  /** Global complex-field nesting depth (begin++/end--), spanning paragraphs. */
  depth: number;
  /** Instruction text of the current top-level (depth-1) field, accumulated. */
  topInstr: string;
  /** The TOC field that is open, and the one to stamp on the block being built: open when
   *  that started, or opened during it (kept set through the block that closes it). */
  openToc: { instruction: string } | null;
  markToc: { instruction: string } | null;
  next: { n: number };
  registry: Record<string, FieldDef>;
}

/** `registry`: the fields of the document so far, when a further part is read. */
const newFieldTrack = (registry: Record<string, FieldDef> = {}): FieldTrack => ({ depth: 0, topInstr: "", openToc: null, markToc: null, next: { n: Object.keys(registry).reduce((n, id) => Math.max(n, Number(id.slice(5)) + 1), 0) }, registry });

const isToc = (instr: string): boolean => /^\s*TOC\b/i.test(instr);

/** The instruction of a top-level field is complete. */
function openToc(ft: FieldTrack): void {
  if (ft.openToc === null && isToc(ft.topInstr)) ft.openToc = ft.markToc = { instruction: ft.topInstr };
}

/** UTF-16 offset accumulated so far in a paragraph's inline list (runs count
 *  their text; a page or column break occupies one offset; images contribute nothing). */
function inlineOffset(out: IRInline[]): number {
  let n = 0;
  for (const inl of out) {
    if (inl.kind === "run") n += inl.text.length;
    else if (inl.kind === "break") n += 1;
  }
  return n;
}

export function parseDocumentXml(xmlText: string, partName: string, warnings: WarningSink, sources = false): IRDocument {
  const doc = rootEl(parseXml(xmlText, partName), "w:document");
  const body = doc && el(doc, "w:body");
  if (!body) {
    throw new ImportError("MALFORMED_XML", `${partName} has no w:document/w:body root.`);
  }
  const sdts: Record<string, IRSdtProps> = {};
  const ctx: ParseCtx = { warnings, namespaces: namespacesOf(doc), fieldTokens: false, sdts, nextSdt: { n: 0 }, blockSdtStack: [], inlineSdtStack: [], pendingBookmarks: [], currentBookmarks: null, pendingMarkers: [], currentMarkers: null, trackFields: true, fieldTrack: newFieldTrack(), sources, tables: { part: BODY, count: 0 } };

  const blocks = walkStory(children(body), ctx);
  for (const b of blocks) if (b.kind === "paragraph") ownParagraph(b, ctx);

  const sectPr = el(body, "w:sectPr");
  const section = sectPr ? parseSection(sectPr, warnings) : null;

  // w:background is document-global (sibling of w:body) — the page fill color.
  const bgEl = doc ? el(doc, "w:background") : undefined;
  const bgColor = bgEl ? attr(bgEl, "w:color") : undefined;
  const pageColorHex = bgColor && bgColor !== "auto" ? bgColor : undefined;

  const fields = ctx.fieldTrack.registry;
  const out: IRDocument =
    Object.keys(fields).length > 0 ? { blocks, section, sdts, fields } : { blocks, section, sdts };
  if (pageColorHex) out.pageColorHex = pageColorHex;
  return out;
}

/** header1.xml / footer1.xml — same block content under a w:hdr / w:ftr root.
 *  Pass the document's sdt registry so band controls join the same id space. */
export function parseHeaderFooterXml(
  xmlText: string,
  partName: string,
  warnings: WarningSink,
  sdts: Record<string, IRSdtProps> = {},
  watermarks: IRWatermark[] = [],
  fields: Record<string, FieldDef> = {},
): IRBlock[] {
  const nodes = parseXml(xmlText, partName);
  const root = rootEl(nodes, "w:hdr") ?? rootEl(nodes, "w:ftr");
  if (!root) {
    throw new ImportError("MALFORMED_XML", `${partName} has no w:hdr/w:ftr root.`);
  }
  const ctx: ParseCtx = { warnings, watermarks, namespaces: namespacesOf(root), fieldTokens: true, sdts, nextSdt: { n: Object.keys(sdts).length }, blockSdtStack: [], inlineSdtStack: [], pendingBookmarks: [], currentBookmarks: null, pendingMarkers: [], currentMarkers: null, trackFields: false, fieldTrack: newFieldTrack(fields), tables: { part: /[^/]*(?=\.xml$)/.exec(partName)?.[0] ?? partName, count: 0 } };
  return walkStory(children(root), ctx);
}

const BOOKMARK_IGNORE = new Set(["_GoBack", "_Toc_Placeholder"]);
function bookmarkName(node: XmlNode): string | null {
  const name = attr(node, "w:name");
  return name && !BOOKMARK_IGNORE.has(name) ? name : null;
}

// ---------------------------------------------------------------------------
// Block-level walk

/** Alignment of a display equation from `m:oMathPara/m:oMathParaPr/m:jc`. */
function mathParaJc(node: XmlNode): "left" | "center" | "right" | undefined {
  const pr = el(node, "m:oMathParaPr");
  const jc = pr ? el(pr, "m:jc") : undefined;
  const v = jc ? attr(jc, "m:val") : undefined;
  if (v === "left" || v === "right") return v;
  if (v === "center" || v === "centerGroup") return "center";
  return undefined;
}

/** The size of an equation's letters in half-points, if they have one of their own. `p`: the
 *  paragraph of a display equation. Its mark had the size in files of ours up to 0.13, where the
 *  letters say nothing about their look at all; Word doesn't go by it. */
function mathSize(math: XmlNode, p?: XmlNode): { sizeHalfPoints?: number } {
  const mark = p && !findDeep(math, "w:rPr") ? el(p, "w:pPr") : undefined;
  const look = mark && el(mark, "w:rPr");
  const sz = mark ? look && el(look, "w:sz") : findDeep(math, "w:sz");
  const size = sz ? Number(attr(sz, "w:val")) : NaN;
  return size > 0 && Number.isFinite(size) ? { sizeHalfPoints: size } : {};
}

/** Whether the paragraphs from `from` on are a BIBLIOGRAPHY field and nothing else: the index
 *  of its last one, or -1. `spare` is how many paragraphs may be read in vain: a broken file can
 *  begin a list in each that never ends. */
function bibliographyEnd(nodes: XmlNode[], from: number, spare: { left: number }): number {
  let depth = 0;
  let instr = "";
  let state: "before" | "open" | "done" = "before";
  /** False if there is text outside the field. */
  const scan = (n: XmlNode): boolean => {
    if (n.tagName === "w:fldChar") {
      const type = attr(n, "w:fldCharType");
      if (type === "begin" && state === "done") return false;
      if (type === "begin") {
        depth++;
        state = "open";
      } else if (type === "end" && --depth === 0) state = "done";
      else if (type === "separate" && depth === 1 && !/^\s*BIBLIOGRAPHY\b/i.test(instr)) return false;
    } else if (n.tagName === "w:instrText" && depth === 1) instr += textOf(n);
    else if ((n.tagName === "w:t" || n.tagName === "w:drawing") && state !== "open") return false;
    return children(n).every(scan);
  };
  if (spare.left < 0) return -1;
  for (let i = from; i < nodes.length; i++, spare.left--) {
    const node = nodes[i]!;
    // A section that ends in it has to stay.
    if (node.tagName === "w:p" && (!scan(node) || findDeep(node, "w:sectPr"))) return -1;
    if (state === "before") return -1;
    if (state === "done") {
      spare.left += i - from;
      return i;
    }
  }
  return -1;
}

/** The bibliography that a content control is, or holds with a heading of its own. */
const isBibliographyControl = (sdt: XmlNode): boolean => {
  const pr = el(sdt, "w:sdtPr");
  return !!pr && !!(el(pr, "w:bibliography") || val(el(pr, "w:docPartObj") ?? pr, "w:docPartGallery") === "Bibliographies");
};

/** The content of the body, a cell, a note or a text box. A field ends where it began. A text box
 *  is in the middle of a paragraph, which goes on after it with the bookmarks that it had. */
function walkStory(nodes: XmlNode[], ctx: ParseCtx): IRBlock[] {
  const { open, openForm, currentBookmarks, currentMarkers, pendingBookmarks, pendingMarkers } = ctx;
  const inParagraph = currentMarkers !== null;
  Object.assign(ctx, { open: undefined, openForm: undefined, currentBookmarks: null, currentMarkers: null });
  if (inParagraph) Object.assign(ctx, { pendingBookmarks: [], pendingMarkers: [] });
  const out: IRBlock[] = [];
  walkBlocks(nodes, out, ctx);
  if (ctx.open) endOpen(ctx, false);
  if (ctx.openForm) formLost(ctx);
  // What ends behind the last paragraph ends with it: no other follows here.
  const last = out.at(-1);
  if (last?.kind === "paragraph") {
    const at = { offset: inlineOffset(last.inlines), inlineIndex: last.inlines.length };
    const ends = ctx.pendingMarkers.filter((m) => m.kind === "end");
    if (ends.length > 0) last.bookmarkMarkers = [...(last.bookmarkMarkers ?? []), ...ends.map((m) => ({ ...m, ...at }))];
    ctx.pendingMarkers = ctx.pendingMarkers.filter((m) => m.kind !== "end");
  }
  Object.assign(ctx, { open, openForm, currentBookmarks, currentMarkers });
  if (inParagraph) Object.assign(ctx, { pendingBookmarks, pendingMarkers });
  return out;
}

/** The host works its fields out as paragraphs, so one that has a paragraph for itself is that
 *  paragraph. */
function ownParagraph(p: IRParagraph, ctx: ParseCtx): void {
  const id = p.inlines[0]?.fieldId;
  const def = id !== undefined ? ctx.fieldTrack.registry[id] : undefined;
  if (def?.kind !== "builtin" || def.spec || !isHostField(def.instruction) || p.inlines.some((x) => x.fieldId !== id)) return;
  def.kind = "custom";
  if (!p.inlines.every(isPlaceholder)) return;
  p.inlines = [];
  p.fieldId = def.id;
}

function walkBlocks(nodes: XmlNode[], out: IRBlock[], ctx: ParseCtx, citedOnly = false): void {
  let skipTo = -1;
  const spare = { left: 20_000 };
  for (const [index, node] of nodes.entries()) {
    if (index <= skipTo) continue;
    if (ctx.sources && node.tagName === "w:p" && ctx.fieldTrack.depth === 0) {
      const end = bibliographyEnd(nodes, index, spare);
      if (end >= 0) {
        out.push({ kind: "bibliography", all: !citedOnly, ...(isLocked(findDeep(node, "w:fldChar")) ? { locked: true as const } : {}), ...(ctx.blockSdtStack.length ? { sdtPath: [...ctx.blockSdtStack] } : {}) });
        skipTo = end;
        continue;
      }
    }
    if (ctx.trackFields) ctx.fieldTrack.markToc = ctx.fieldTrack.openToc;
    if (ctx.openForm && ["w:tbl", "w:sdt", "m:oMathPara"].includes(node.tagName)) ctx.openForm.broken = true;
    switch (node.tagName) {
      case "w:p": {
        const before = ctx.open;
        const p = parseParagraph(node, ctx);
        if (before && before === ctx.open && p.inlines.length === 0) before.blocks.push(p);
        if (ctx.trackFields && ctx.fieldTrack.markToc) p.tocField = ctx.fieldTrack.markToc;
        if (ctx.blockSdtStack.length) p.sdtPath = [...ctx.blockSdtStack];
        out.push(p);
        break;
      }
      case "w:tbl": {
        const t = parseTable(node, ctx);
        ctx.open?.blocks.push(t);
        if (ctx.blockSdtStack.length) t.sdtPath = [...ctx.blockSdtStack];
        out.push(t);
        break;
      }
      case "w:sdt": {
        const content = el(node, "w:sdtContent");
        if (!content) break;
        if (ctx.sources && isBibliographyControl(node)) {
          walkBlocks(children(content), out, ctx, val(el(node, "w:sdtPr")!, "w:tag") === CITED_ONLY);
          break;
        }
        if (ctx.watermarks && holdsWatermark(node)) {
          walkBlocks(children(content), out, ctx);
          break;
        }
        const props = parseSdtPr(el(node, "w:sdtPr"));
        if (!props) {
          // No usable w:sdtPr — a transparent container; unwrap.
          ctx.warnings.add("sdt-unwrapped", "Content controls were unwrapped to their content.");
          walkBlocks(children(content), out, ctx);
          break;
        }
        // Block-level control: push its id so contained blocks carry it as part of
        // their sdtPath ancestry (supports nesting). Inner blocks are stamped at
        // their own w:p/w:tbl emit sites above.
        const sdtId = `sdt${ctx.nextSdt.n++}`;
        ctx.sdts[sdtId] = props;
        ctx.blockSdtStack.push(sdtId);
        walkBlocks(children(content), out, ctx);
        ctx.blockSdtStack.pop();
        break;
      }
      case "w:bookmarkStart": {
        // Block-level bookmark — attach to the start (offset 0) of the next paragraph.
        const name = bookmarkName(node);
        const idAttr = attr(node, "w:id");
        if (name) {
          ctx.pendingBookmarks.push(name);
          if (idAttr) ctx.pendingMarkers.push({ id: idAttr, name, kind: "start", offset: 0, inlineIndex: 0 });
        }
        break;
      }
      case "w:bookmarkEnd": {
        const idAttr = attr(node, "w:id");
        if (idAttr) ctx.pendingMarkers.push({ id: idAttr, kind: "end", offset: 0, inlineIndex: 0 });
        break;
      }
      case "m:oMathPara": {
        // Word has it in a paragraph.
        walkBlocks([{ tagName: "w:p", attributes: {}, children: [node] }], out, ctx);
        break;
      }
      case "w:customXml":
      case "w:ins":
      case "w:moveTo":
        walkBlocks(children(node), out, ctx);
        break;
      case "mc:AlternateContent":
        walkBlocks(alternative(node), out, ctx);
        break;
      case "w:sectPr":
        break; // handled by the caller
      default:
        break; // proofing marks, etc.
    }
  }
}

// ---------------------------------------------------------------------------
// Paragraphs and inline content

function parseParagraph(p: XmlNode, ctx: ParseCtx): IRParagraph {
  const pPr = el(p, "w:pPr");
  const props = pPr ? decodeParaProps(pPr, ctx.warnings) : {};
  const inlines: IRInline[] = [];
  // Bookmarks: block-level ones that preceded this paragraph, plus any
  // w:bookmarkStart found inside it (collected during walkInlines).
  const bookmarks = ctx.pendingBookmarks;
  ctx.pendingBookmarks = [];
  ctx.currentBookmarks = bookmarks;
  // Block-level markers (pending from before this paragraph) sit at its start;
  // inline markers accumulate during walkInlines.
  const markers = ctx.pendingMarkers;
  ctx.pendingMarkers = [];
  ctx.currentMarkers = markers;
  // Complex fields (w:fldChar begin → instr → separate → result → end) span
  // multiple runs; the state lives at paragraph scope.
  const field: FieldState = { depth: 0, instr: "", suppressResult: false, data: [], forms: [] };
  if (ctx.openForm) {
    ctx.openForm.form.start = 0;
    field.forms.push(ctx.openForm.form);
  }
  if (ctx.open) {
    ctx.open.among.push(inlines);
    Object.assign(field, { depth: 1, separated: true, kept: ctx.open.def, resultFieldId: ctx.open.def.id, resultStart: 0 });
  }
  walkInlines(children(p), inlines, ctx, field);
  if (field.suppressResult) ctx.warnings.add("field-unclosed", "A field has no end. What stands behind it in its paragraph was left out.");
  const displayed = el(p, "m:oMathPara");
  if (displayed) for (const x of inlines) if (x.kind === "mathPara") x.props = { ...mathSize(displayed, p), ...x.props };
  if (field.kept && ctx.open) tagResult(field.kept, inlines, 0);
  else if (field.kept) {
    // It goes on in the next paragraph.
    if (isForeign(field.kept)) {
      ctx.open = { def: field.kept, among: [inlines], blocks: [] };
      if (inlines.length === field.resultStart) field.kept.startsBefore = true;
      tagResult(field.kept, inlines, field.resultStart!);
    } else letGo(field.kept, inlines, ctx);
  }
  goOn(field.forms, inlines, ctx);
  if (field.forms.some((f) => tagLink(f.instr, inlines, f.start, ctx))) ctx.warnings.add("link-over-paragraphs", "A link that goes on over several paragraphs is only on the first.");
  ctx.currentBookmarks = null;
  ctx.currentMarkers = null;
  const para: IRParagraph = { kind: "paragraph", props, inlines };
  const carried = carryParagraph(pPr);
  if (carried) para.carried = carried;
  if (bookmarks.length > 0) para.bookmarks = bookmarks;
  if (markers.length > 0) para.bookmarkMarkers = markers;
  // w14:paraId/textId — Word's persistent paragraph ids, preserved verbatim.
  const paraId = attr(p, "w14:paraId");
  if (paraId) para.paraId = paraId;
  const textId = attr(p, "w14:textId");
  if (textId) para.textId = textId;
  return para;
}

interface FieldState {
  depth: number;
  instr: string;
  /** The instruction of the outermost field is complete. */
  separated?: boolean;
  /** True between "separate" and "end" when the field became a token — the
   *  cached result runs must not ALSO be emitted. */
  suppressResult: boolean;
  /** Set between "separate" and "end" for a PAGEREF field: the bookmark it points
   *  at. Its cached result runs (the page number) are tagged with this in-document
   *  anchor so a TOC whose entries are plain text + a PAGEREF (no surrounding
   *  hyperlink) still maps each entry to its heading for "recalculate TOC". */
  pagerefAnchor?: string | undefined;
  /** Set between "separate" and "end" for a built-in inline field whose cached
   *  result we keep (DATE/TIME/IF): the field id stamped on those result runs so
   *  they import as an editable field object. */
  resultFieldId?: string | undefined;
  /** The field that is open, if it is only kept (keptField). */
  kept?: FieldDef | undefined;
  /** Its instruction has braces that aren't those of a field in it. */
  braces?: boolean;
  /** The w:fldData of it and of those in its instruction. */
  data: string[];
  /** Where its result begins. */
  resultStart?: number;
  /** The fields that are open, the innermost last. */
  forms: FormStart[];
}

/** Built-in inline fields the editor models as field objects (PAGE/NUMPAGES emit a
 *  {page}/{pages} token; DATE/TIME/IF keep their materialized cached result). */
const BUILTIN_INLINE = new Set(["PAGE", "NUMPAGES", "DATE", "TIME", "IF", "REF", "PAGEREF", "NOTEREF", "SEQ", "STYLEREF"]);
/** Placeholder style for an IF spec's true/false runs parsed from the instruction
 *  (their text round-trips; the displayed result keeps its own resolved style). */
const FIELD_SPEC_STYLE: CharStyle = { fontFamily: "", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000000" };

/** The {page}/{pages} token (with format suffix) the layout substitutes per page. */
const pageTokenFor = (spec: FieldSpec): string => (spec.type === "NUMPAGES" || spec.type === "PAGE" ? pageToken(spec) : "");

/** " PAGE \\* roman \\* MERGEFORMAT " → "{page:roman}". Layout substitutes per page. It gets a
 *  definition only if the token doesn't say all. */
function fieldToken(instr: string, ctx: ParseCtx): { text: string; fieldId?: string } | undefined {
  const parsed = parseFieldInstruction(instr);
  if (parsed.name === "NUMPAGES") return { text: "{pages}" };
  if (parsed.name === "SECTIONPAGES") return { text: "{pages}", fieldId: addField(instr, "SECTIONPAGES", { type: "NUMPAGES", ofSection: true }, ctx).id };
  if (parsed.name === "PAGE") {
    const spec = parseFieldSpec(parsed, FIELD_SPEC_STYLE);
    if (spec?.type !== "PAGE") return { text: "{page}" };
    return { text: pageToken(spec), ...(spec.numFmt === "arabic" ? { fieldId: addField(instr, "PAGE", spec, ctx).id } : {}) };
  }
  // `= { PAGE } - 1` isn't worked out. The number of the page is nearer to it than that of
  // the page Word saw last.
  const counted = parsed.name.startsWith("=") ? instr.match(/\{\s*(NUM)?PAGES?\b/) : null;
  return counted ? { text: counted[1] ? "{pages}" : "{page}", fieldId: addField(instr, "=", undefined, ctx).id } : undefined;
}

/** A field that belongs to another program (Zotero, Mendeley, EndNote) or to the host. */
const isForeign = (def: FieldDef): boolean => isCustomFieldInstruction(def.instruction);

const isLocked = (begin: XmlNode | undefined): boolean => {
  const lock = begin && attr(begin, "w:fldLock");
  return lock !== undefined && !isOff(lock);
};

/** Such a field, and any other that isn't modelled, stays one, with what it said last: lost,
 *  it would say the same for ever in the file that is saved. The list of a TOC and the text of a link
 *  aren't such fields, nor are those that have more to them than their instruction. What somebody
 *  locked in Word is to stay as it says, so it is text: Word would work out an open field. */
function keptField(instr: string, begin: XmlNode | undefined, ctx: ParseCtx, braces: boolean, data: readonly string[] = []): FieldDef | undefined {
  if (isCustomFieldInstruction(instr)) {
    // Its picture is all that a file of ours may have of it.
    if (/^(INCLUDEPICTURE|IMPORT)$/.test(parseFieldInstruction(instr).name) && actsOnOpening(instr)) {
      ctx.warnings.add("field-as-text", "Pictures that Word would load from another computer stay as it showed them last.");
      return undefined;
    }
    const def = addField(instr, parseFieldInstruction(instr).name, undefined, ctx);
    if (data.some(Boolean)) def.data = [...data];
    return def;
  }
  const { name, args } = parseFieldInstruction(instr);
  if (!name || /^(TOC|FORM\w+)$/.test(name) || (name === "HYPERLINK" && (!ctx.fieldTokens || args.some((a) => /^\\l$/i.test(a))))) return undefined;
  // But a list of sources that we locked ourselves stays one.
  if (isLocked(begin) && name !== "BIBLIOGRAPHY") return undefined;
  // `MACROBUTTON None {Name}`: here braces mean a field in the instruction, and it would be saved as one.
  if (braces) return undefined;
  if (!ctx.fieldTokens) return /^(?:PAGE)?REF$/.test(name) && isTocBookmark(args[0] ?? "") ? undefined : Object.assign(addField(instr, name, undefined, ctx), isLocked(begin) ? { locked: true } : {});
  // The numbers of captions are those of the text. What has other fields in it isn't worked out.
  const spec = name === "SEQ" || instr.includes("{") ? undefined : parseFieldSpec(parseFieldInstruction(instr), FIELD_SPEC_STYLE);
  return Object.assign(addField(instr, name, spec, ctx), isLocked(begin) ? { locked: true } : {});
}

/** The end of such a field, whose result is `out` from `start` on. */
function closeKept(def: FieldDef, out: IRInline[], start: number, props: IRRunProps, ctx: ParseCtx): void {
  const result = out.slice(start);
  if (isForeign(def)) {
    if (result.length === 0) out.push(placeholder(def, props));
    tagResult(def, out, start);
    return;
  }
  if (def.spec?.type === "STYLEREF") {
    // One line of text, whatever the chapter's name has in it. If it was empty it may not stay so.
    const text = result.map((x) => (x.kind === "run" ? x.text : " ")).join("");
    const first = result.find((x) => x.kind === "run");
    out.splice(start, result.length, { ...(first ?? { kind: "run", props }), text: text || " ", fieldId: def.id });
    // Partly in a content control, or around another field, it would be written twice.
  } else if (result.some((x) => x.kind !== "run" || inWhich(x) !== inWhich(result[0]) || (x.fieldId ?? def.id) !== def.id)) letGo(def, out, ctx);
  // One with no result in hidden text shows nothing in Word and counts for nothing, not even in the index.
  else if (props.vanish && !def.spec && !result.some((x) => x.kind === "run" && x.text)) letGo(def, out, ctx);
  // A run with no text wouldn't stay: a hidden space holds the place of a result that is empty.
  else if (!result.some((x) => x.kind === "run" && x.text)) out.push({ ...(def.spec ? { kind: "run", text: " ", props, fieldId: def.id } : placeholder(def, props)), ...inControl(ctx) });
  else for (const x of result) x.fieldId = def.id;
}

const placeholder = (def: FieldDef, props: IRRunProps): IRInline => ({ kind: "run", text: " ", props: { ...props, vanish: true }, fieldId: def.id });
const isPlaceholder = (x: IRInline): boolean => x.kind === "run" && x.text === " " && x.props.vanish === true;

const inWhich = (x: IRInline | undefined): string => (x?.kind === "run" ? (x.sdtPath ?? []).join() : "");

/** Everything from `start` on is the result. If more than one paragraph comes of it, or it
 *  goes through content controls, the field is one of blocks. */
function tagResult(def: FieldDef, out: IRInline[], start: number): void {
  for (const x of out.slice(start)) {
    x.fieldId = def.id;
    if ((x.kind !== "run" && x.kind !== "mathInline" && x.kind !== "mathPara") || inWhich(x) !== inWhich(out[start])) def.kind = "custom";
  }
}

/** The field that went on over several paragraphs is over. If the story ended before it did,
 *  it is only text. */
function endOpen(ctx: ParseCtx, whole: boolean): void {
  const { def, among, blocks } = ctx.open!;
  ctx.open = undefined;
  if (!whole) {
    for (const inlines of among) letGo(def, inlines, ctx);
    return;
  }
  def.kind = "custom";
  if (blocks.every((b) => b.kind === "paragraph") && !among.some((inlines) => inlines.some((x) => x.fieldId === def.id))) {
    among[0]!.push(placeholder(def, {}));
    delete def.startsBefore;
  }
  for (const b of blocks) if (b.kind !== "bibliography") b.fieldId = def.id;
}

/** The field can't be kept, and is only text. */
function letGo(def: FieldDef, out: IRInline[], ctx: ParseCtx): void {
  for (const x of out) if (x.fieldId === def.id) delete x.fieldId;
  delete ctx.fieldTrack.registry[def.id];
}

const formLost = (ctx: ParseCtx): void => {
  ctx.openForm = undefined;
  ctx.warnings.add("form-fields", "A form field that is part of another field, or goes around a table or a content control, was read as its text.");
};

function withinField(field: FieldState): FormStart["within"] {
  if (field.depth === 0) return undefined;
  if (!field.separated || field.suppressResult) return "hidden";
  return field.resultFieldId !== undefined || field.forms.some((f) => formKind(f.instr)) ? "shown" : undefined;
}

/** A field is over. If it is one of a form, what it shows is in a control now. */
function closeForm(form: FormStart, out: IRInline[], ctx: ParseCtx, field: FieldState): void {
  const open = ctx.openForm?.form === form ? ctx.openForm : undefined;
  const made = formField(form.begin, form.instr);
  if (!made) return;
  const { props, shows } = made;
  if (form.within || form.controls !== ctx.inlineSdtStack.join() || open?.broken || (open && open.around !== ctx.blockSdtStack.join())) {
    if (shows !== undefined && form.within !== "hidden") out.push({ kind: "run", text: shows, props: form.props, ...(field.resultFieldId ? { fieldId: field.resultFieldId } : {}) });
    return formLost(ctx);
  }
  ctx.openForm = undefined;
  const from = form.start ?? out.length;
  const id = `sdt${ctx.nextSdt.n++}`;
  ctx.sdts[id] = props;
  if (shows !== undefined) {
    out.splice(from);
    const offset = inlineOffset(out);
    for (const m of ctx.currentMarkers ?? []) if ((m.inlineIndex ?? 0) > from) Object.assign(m, { offset, inlineIndex: from });
    out.push({ kind: "run", text: shows, props: form.props });
  } else {
    const among = [...(open?.among ?? []), { inlines: out, from }];
    if (!among.some((a) => a.inlines.slice(a.from).some((x) => x.kind !== "run" || x.text))) out.push({ kind: "run", text: FORM_BLANK, props: form.props });
    if (among.every((a) => a.inlines.slice(a.from).every((x) => x.kind === "run" && !x.text.trim()))) props.placeholder = true;
    for (const a of open?.among ?? []) tagForm(a.inlines, a.from, id, ctx);
  }
  tagForm(out, from, id, ctx);
}

/** Its control is within those that are around the field, and around those that are in it. */
function tagForm(out: IRInline[], from: number, id: string, ctx: ParseCtx): void {
  const depth = ctx.inlineSdtStack.length;
  for (const x of out.slice(from)) {
    if (x.kind !== "run") continue;
    const path = x.sdtPath ?? ctx.inlineSdtStack;
    x.sdtPath = [...path.slice(0, depth), id, ...path.slice(depth)];
  }
}

/** A paragraph is over, and these fields aren't. */
function goOn(forms: readonly FormStart[], inlines: IRInline[], ctx: ParseCtx): void {
  const form = forms.find((f) => formKind(f.instr));
  if (!form) return;
  if (formKind(form.instr) !== "plainText" || form.start === undefined) return formLost(ctx);
  if (ctx.openForm?.form !== form) ctx.openForm = { form, among: [], around: ctx.blockSdtStack.join() };
  ctx.openForm.among.push({ inlines, from: form.start });
}

/** The in-document bookmark a TOC entry points at, from its field instruction:
 *  ` PAGEREF _Toc12345 \h ` or ` HYPERLINK \l "_Toc12345" ` → "_Toc12345". Word
 *  writes TOC entries as a HYPERLINK field wrapping the label + a nested PAGEREF
 *  for the number; either carries the same target. */
function anchorFromInstr(instr: string): string | undefined {
  const m = instr.match(/\bPAGEREF\s+("[^"]+"|\S+)/) ?? instr.match(/\bHYPERLINK\s+\\l\s+("[^"]+"|\S+)/);
  return m ? m[1]!.replace(/^"|"$/g, "") : undefined;
}

/** A link can be a field with its address: ` HYPERLINK "https://example.com" \l "place" `. Whether it is one. */
function tagLink(instr: string, out: IRInline[], start: number | undefined, ctx: ParseCtx): boolean {
  const { name, args } = parseFieldInstruction(instr);
  if (ctx.fieldTokens || start === undefined || name !== "HYPERLINK" || !args[0] || args[0].startsWith("\\")) return false;
  const place = args[args.findIndex((a) => /^\\l$/i.test(a)) + 1];
  const linkUrl = args[0] + (place && place !== args[0] ? `#${place}` : "");
  for (const x of out.slice(start)) {
    if (x.kind !== "run" && x.kind !== "mathInline" && x.kind !== "mathPara") continue;
    if (x.props?.linkRelId === undefined && x.props?.linkUrl === undefined) x.props = { ...x.props, linkUrl };
  }
  return true;
}

function walkInlines(nodes: XmlNode[], out: IRInline[], ctx: ParseCtx, field: FieldState): void {
  for (const node of nodes) {
    switch (node.tagName) {
      case "w:r":
        parseRun(node, out, ctx, field);
        break;
      case "w:hyperlink": {
        // Tag the contained runs with the link target — r:id is an external
        // rel (URL, resolved in mapToModel), w:anchor an in-document bookmark.
        const relId = attr(node, "r:id");
        const anchor = attr(node, "w:anchor");
        const start = out.length;
        walkInlines(children(node), out, ctx, field);
        if (relId || anchor) {
          for (let i = start; i < out.length; i++) {
            const inline = out[i]!;
            // Runs and inline equations both carry link metadata (math under
            // w:hyperlink is valid OOXML); other inline kinds don't.
            const props = inline.kind === "run" ? inline.props : inline.kind === "mathInline" || inline.kind === "mathPara" ? (inline.props ??= {}) : undefined;
            if (!props) continue;
            if (relId) props.linkRelId = relId;
            else if (anchor) props.linkAnchor = anchor;
          }
        }
        break;
      }
      case "w:sdt": {
        const content = el(node, "w:sdtContent");
        if (!content) break;
        if (ctx.watermarks && holdsWatermark(node)) {
          walkInlines(children(content), out, ctx, field);
          break;
        }
        const pr = el(node, "w:sdtPr");
        if (pr && el(pr, "w:citation")) {
          // The field in it says all that the control would.
          walkInlines(children(content), out, ctx, field);
          break;
        }
        const props = parseSdtPr(pr);
        if (!props) {
          ctx.warnings.add("sdt-unwrapped", "Content controls were unwrapped to their content.");
          walkInlines(children(content), out, ctx, field);
          break;
        }
        // Inline control: push its id so runs created inside (via parseRun) carry
        // it on their sdtPath ancestry — recursion handles inline-in-inline nesting.
        const sdtId = `sdt${ctx.nextSdt.n++}`;
        ctx.sdts[sdtId] = props;
        ctx.inlineSdtStack.push(sdtId);
        const start = out.length;
        walkInlines(children(content), out, ctx, field);
        if (out.slice(start).every((x) => x.kind === "run" && !x.text && x.props.footnoteId === undefined && x.props.endnoteId === undefined)) {
          out.splice(start, out.length, { kind: "run", text: " ", props: { ...firstRunProps(content), vanish: true }, sdtPath: [...ctx.inlineSdtStack], ...(field.resultFieldId ? { fieldId: field.resultFieldId } : {}) }); // see holdsEmptySdt
        }
        ctx.inlineSdtStack.pop();
        break;
      }
      case "w:fldSimple": {
        const instr = attr(node, "w:instr") ?? "";
        const merge = field.depth === 0 ? mergeField(instr, ctx) ?? citationField(instr, node, ctx) : undefined;
        const inline = ctx.trackFields && !merge ? inlineField(instr, ctx, out.at(-1)) : undefined;
        const token = inline ? { text: pageTokenFor(inline.spec!), fieldId: inline.id } : ctx.fieldTokens && !merge ? fieldToken(instr, ctx) : undefined;
        if (token?.text) {
          out.push({ kind: "run", props: firstRunProps(node), ...token });
          break;
        }
        if (ctx.trackFields && ctx.fieldTrack.openToc === null && isToc(instr)) ctx.fieldTrack.markToc = { instruction: instr };
        const outer = field.resultFieldId;
        const kept = !merge && !inline && field.depth === 0 ? keptField(instr, node, ctx, /[{}]/.test(instr)) : undefined;
        if (merge ?? inline ?? kept) field.resultFieldId = merge ?? (inline ?? kept)!.id;
        const start = out.length;
        walkInlines(children(node), out, ctx, field); // cached result runs
        if (merge) {
          showMergeField(merge, out, start, firstRunProps(node), ctx);
          spaceBefore(merge, out, start, ctx);
        }
        if (kept) closeKept(kept, out, start, firstRunProps(node), ctx);
        tagLink(instr, out, start, ctx);
        field.resultFieldId = outer;
        break;
      }
      case "w:smartTag":
      case "w:customXml":
      case "w:dir":
      case "w:bdo":
      case "w:ins": // accepted tracked insertion
      case "w:moveTo":
        walkInlines(children(node), out, ctx, field);
        break;
      case "mc:AlternateContent":
        walkInlines(alternative(node), out, ctx, field);
        break;
      case "w:del": // tracked deletion — content is already "deleted"
        break;
      case "w:bookmarkStart": {
        const name = bookmarkName(node);
        const idAttr = attr(node, "w:id");
        if (name && ctx.currentBookmarks) ctx.currentBookmarks.push(name);
        if (name && idAttr && ctx.currentMarkers) {
          ctx.currentMarkers.push({ id: idAttr, name, kind: "start", offset: inlineOffset(out), inlineIndex: out.length });
        }
        break;
      }
      case "w:bookmarkEnd": {
        const idAttr = attr(node, "w:id");
        if (idAttr && ctx.currentMarkers) ctx.currentMarkers.push({ id: idAttr, kind: "end", offset: inlineOffset(out), inlineIndex: out.length });
        break;
      }
      case "m:oMath": {
        // Inline equation → a single-U+FFFC run carrying the MathML AST.
        const [root] = mathRoots([node], ctx);
        if (root) out.push({ kind: "mathInline", root, props: mathSize(node), ...inControl(ctx), ...(field.resultFieldId ? { fieldId: field.resultFieldId } : {}) });
        break;
      }
      case "m:oMathPara": {
        const roots = mathRoots(els(node, "m:oMath"), ctx);
        const align = mathParaJc(node);
        if (roots.length > 0) out.push({ kind: "mathPara", roots, props: mathSize(node), ...(align ? { align } : {}), ...inControl(ctx), ...(field.resultFieldId ? { fieldId: field.resultFieldId } : {}) });
        break;
      }
      default:
        break; // w:pPr, w:proofErr, comment ranges, …
    }
  }
}

/** Word wraps newer markup (drawings, groups) in AlternateContent: mc:Choice has the real
 *  content, mc:Fallback a legacy stand-in. */
function alternative(node: XmlNode): XmlNode[] {
  const chosen = el(node, "mc:Choice") ?? el(node, "mc:Fallback");
  return chosen ? children(chosen) : [];
}

const inControl = (ctx: ParseCtx): { sdtPath?: string[] } => (ctx.inlineSdtStack.length > 0 ? { sdtPath: [...ctx.inlineSdtStack] } : {});

/** What the formulas say. One that was deleted says nothing. */
function mathRoots(formulas: XmlNode[], ctx: ParseCtx): MathRow[] {
  return formulas.flatMap((formula) => {
    const deleted = findDeep(formula, "w:del");
    if (deleted || findDeep(formula, "w:ins")) ctx.warnings.add("math-changes", "Tracked changes inside formulas were accepted.");
    const root = ommlToMathml(formula);
    return deleted && root.children.length === 0 ? [] : [root];
  });
}

/** Props of the first run inside a container — used to style synthesized
 *  field-token runs like the field's visible result. */
function firstRunProps(container: XmlNode): IRRunProps {
  const run = findDeep(container, "w:r");
  const rPr = run && el(run, "w:rPr");
  return rPr ? decodeRunProps(rPr) : {};
}

/** A single w:r can hold many content children (w:t, w:tab, w:br, …).
 *  Text accumulates into one IR run, line breaks included; page and column breaks flush
 *  and emit a break marker. */
function parseRun(r: XmlNode, out: IRInline[], ctx: ParseCtx, field: FieldState): void {
  const rPr = el(r, "w:rPr");
  const base = rPr ? decodeRunProps(rPr) : {};
  let props = base;
  // Snapshot the open inline-control ancestry onto every run this w:r produces.
  const startIdx = out.length;
  const sdtPath = ctx.inlineSdtStack.length ? [...ctx.inlineSdtStack] : undefined;
  let text = "";
  const flush = (): void => {
    if (text.length > 0) {
      // Tag a PAGEREF's cached result (the page number) with its in-document
      // anchor so TOC entries lacking a surrounding hyperlink still map to their
      // heading. A real hyperlink wrapper overrides this afterwards (same target).
      if (field.pagerefAnchor && props.linkAnchor === undefined && props.linkRelId === undefined) {
        props.linkAnchor = field.pagerefAnchor;
      }
      out.push({ kind: "run", text, props, ...(field.resultFieldId ? { fieldId: field.resultFieldId } : {}) });
    }
    text = "";
  };
  /** A note's number, or the mark of its own that the rest of the run is, up to another note or a page break. */
  const noteMark = (note: Pick<IRRunProps, "footnoteId" | "endnoteId">, node: XmlNode, behind: XmlNode[]): void => {
    const own = attr(node, "w:customMarkFollows");
    const end = behind.findIndex((n) => /^w:(?:foot|end)noteReference$/.test(n.tagName) || startsPage(n));
    const mark = behind.slice(0, end < 0 ? undefined : end);
    const has = mark.some((n) => n.tagName === "w:sym" || (n.tagName === "w:t" && textOf(n).trim() !== ""));
    if (own !== undefined && !isOff(own) && has) props = { ...base, ...note, noteMark: true };
    else {
      props = base;
      out.push({ kind: "run", text: "", props: { ...base, ...note } });
    }
  };
  const startsPage = (n: XmlNode): boolean => n.tagName === "w:br" && /^(?:page|column)$/.test(attr(n, "w:type") ?? "");
  const walkContent = (nodes: XmlNode[]): void => {
    for (const node of nodes) {
      switch (node.tagName) {
        case "w:t":
          if (!field.suppressResult) text += textOf(node);
          break;
        case "w:tab":
          if (!field.suppressResult) text += "\t"; // policy (fixed spaces) applied in mapToModel
          break;
        case "w:br": {
          const brType = attr(node, "w:type");
          if (brType === "page" || brType === "column") {
            flush();
            props = base;
            out.push({ kind: "break", [brType]: true });
          } else if (!field.suppressResult) text += "\v";
          break;
        }
        case "w:cr":
          if (!field.suppressResult) text += "\v";
          break;
        case "w:noBreakHyphen":
          text += "‑";
          break;
        case "w:sym": {
          // A symbol-font glyph (font + hex code point). Flush pending text, then
          // emit a standalone run carrying the symbol marker; its text is the
          // decoded glyph so layout/paint render it in the symbol font.
          const font = attr(node, "w:font");
          const charHex = attr(node, "w:char");
          if (font && charHex) {
            flush();
            out.push({
              kind: "run",
              text: symbolGlyph(charHex),
              props: { ...props, symbol: { font, char: charHex.toUpperCase() } },
              ...(field.resultFieldId ? { fieldId: field.resultFieldId } : {}),
            });
          }
          break;
        }
        case "w:drawing": {
          flush();
          const image = parseDrawing(node, ctx);
          const effect = el(el(node, "wp:inline") ?? node, "wp:effectExtent");
          const [above, below] = [numAttr(effect, "t") ?? 0, numAttr(effect, "b") ?? 0];
          if (image) out.push({ ...image, props, ...(above || below ? { effectEmu: { above, below } } : {}) });
          break;
        }
        case "w:pict": {
          flush();
          const image = parseVmlPict(node, ctx);
          if (image) out.push({ ...image, props });
          break;
        }
        case "w:object": {
          flush();
          const object = parseEmbedded(node, ctx);
          const { positionHalfPoints: raiseHalfPoints, ...look } = props;
          if (object) out.push({ kind: "mathInline", root: object.root, props: look, object: { ...object.object, ...(raiseHalfPoints ? { raiseHalfPoints } : {}) }, ...(field.resultFieldId ? { fieldId: field.resultFieldId } : {}) });
          else ctx.warnings.add("objects-skipped", "Embedded OLE objects are not imported.");
          break;
        }
        case "w:instrText":
          // Within an instruction Word writes what a field there said last like this too.
          if (field.depth > 0 && (field.separated || !field.suppressResult)) {
            field.instr += textOf(node);
            if (!field.separated && /[{}]/.test(textOf(node))) field.braces = true;
            // A TOC entry's HYPERLINK/PAGEREF target — remember it so the cached
            // result runs (label + page number) get tagged as in-document links,
            // even when nested (Word nests PAGEREF inside the entry's HYPERLINK).
            const anchor = anchorFromInstr(field.instr);
            if (anchor) field.pagerefAnchor = anchor;
          }
          // Block-scoped custom-field tracker: accumulate the TOP-level field's
          // instruction (nested fields' instrText belongs to them, not the field
          // whose result region we're capturing).
          if (ctx.trackFields && ctx.fieldTrack.depth === 1) ctx.fieldTrack.topInstr += textOf(node);
          {
            const form = field.forms.at(-1);
            if (form && form.start === undefined) form.instr += textOf(node);
          }
          break;
        case "w:fldChar":
          flush(); // a run can hold a whole field
          handleFldChar(node, props, out, ctx, field);
          break;
        case "mc:AlternateContent": {
          walkContent(alternative(node));
          break;
        }
        case "w:r":
          flush();
          parseRun(node, out, ctx, field);
          break;
        case "w:ruby": {
          flush();
          ctx.warnings.add("ruby-in-brackets", "Phonetic guides can't be shown above the text. They stand in brackets behind it.");
          const [base, guide] = ["w:rubyBase", "w:rt"].map((tag) => children(el(node, tag) ?? node));
          walkInlines(base!, out, ctx, field);
          const start = out.length;
          walkInlines(guide!, out, ctx, field);
          if (out.length > start) {
            const bracket = (text: string): IRInline => ({ kind: "run", text, props, ...(field.resultFieldId ? { fieldId: field.resultFieldId } : {}) });
            out.splice(start, 0, bracket("("));
            out.push(bracket(")"));
          }
          break;
        }
        case "w:footnoteReference": {
          // The marker run: text becomes the note number in mapToModel.
          const fnId = attr(node, "w:id");
          if (fnId !== undefined) {
            flush();
            noteMark({ footnoteId: fnId }, node, nodes.slice(nodes.indexOf(node) + 1));
          }
          break;
        }
        case "w:endnoteReference": {
          // The marker run: text becomes the note number in mapToModel.
          const enId = attr(node, "w:id");
          if (enId !== undefined) {
            flush();
            noteMark({ endnoteId: enId }, node, nodes.slice(nodes.indexOf(node) + 1));
          }
          break;
        }
        case "w:footnoteRef":
        case "w:endnoteRef":
          // The auto-number placeholder inside a note BODY — engine paints it, behind what stands before it here.
          flush();
          if (ctx.awaitsNumber) for (const x of out) if (x.kind === "run" && x.text) x.props = { ...x.props, noteMark: true };
          ctx.awaitsNumber = false;
          break;
        default:
          break; // w:rPr, w:lastRenderedPageBreak, …
      }
    }
  };
  walkContent(children(r));
  flush();
  if (sdtPath) {
    for (let i = startIdx; i < out.length; i++) {
      const inl = out[i]!;
      if (inl.kind === "run") inl.sdtPath ??= sdtPath; // a form field in it has its own
    }
  }
}

/** Registers a CITATION field. */
function citationField(instruction: string, begin: XmlNode | undefined, ctx: ParseCtx): string | undefined {
  const parsed = parseFieldInstruction(instruction);
  const spec = parsed.name === "CITATION" ? parseFieldSpec(parsed, FIELD_SPEC_STYLE) : undefined;
  if (!spec) return undefined;
  const id = `field${ctx.fieldTrack.next.n++}`;
  ctx.fieldTrack.registry[id] = { id, instruction, name: parsed.name, kind: "builtin", spec, ...(isLocked(begin) ? { locked: true } : {}) };
  return id;
}

/** Registers a field that is different for each recipient of a letter. It is one wherever it
 *  stands, also in a header, a note or a text box. */
function mergeField(instruction: string, ctx: ParseCtx): string | undefined {
  const parsed = parseFieldInstruction(instruction);
  const composed = parsed.name === "ADDRESSBLOCK" || parsed.name === "GREETINGLINE";
  if (!composed && parsed.name !== "MERGEFIELD" && (parsed.name !== "IF" || splitMergeFields(instruction).length < 2)) return undefined;
  const spec = parseFieldSpec(parsed, FIELD_SPEC_STYLE);
  if (!composed && !spec) return undefined;
  const id = `field${ctx.fieldTrack.next.n++}`;
  ctx.fieldTrack.registry[id] = { id, instruction, name: parsed.name, kind: "builtin", ...(spec ? { spec } : {}) };
  return id;
}

/** Word puts the space before a citation into it. What a citation says is worked out here, so that is text before it. */
function spaceBefore(id: string, out: IRInline[], start: number, ctx: ParseCtx): void {
  const first = out[start];
  const space = first?.kind === "run" && ctx.fieldTrack.registry[id]!.spec?.type === "CITATION" ? /^\s+(?=\S)/.exec(first.text)?.[0] : undefined;
  if (first?.kind !== "run" || space === undefined) return;
  const { fieldId: _, ...text } = first;
  out.splice(start, 1, { ...text, text: space }, { ...first, text: first.text.slice(space.length) });
}

/** A merge field, or a condition with one, that shows nothing yet shows its name. */
function showMergeField(id: string, out: IRInline[], start: number, props: IRRunProps, ctx: ParseCtx): void {
  const { spec } = ctx.fieldTrack.registry[id]!;
  if (!spec || out.slice(start).some((x) => x.kind === "run" && x.fieldId === id && x.text)) return;
  const text = spec.type === "MERGEFIELD" ? mergeFieldLabel(spec.name) : spec.type === "IF" ? textOfRuns(evaluateIf(spec)) : "";
  if (text) out.push({ kind: "run", text, props, fieldId: id });
}

/** Registers the field that an instruction stands for, if the editor has it as an object. */
function inlineField(instr: string, ctx: ParseCtx, before?: IRInline): FieldDef | undefined {
  const parsed = parseFieldInstruction(instr);
  if (!BUILTIN_INLINE.has(parsed.name)) return undefined;
  const spec = parseFieldSpec(parsed, FIELD_SPEC_STYLE);
  if (!spec) return undefined;
  // A TOC entry's PAGEREF/REF (auto `_Toc…` anchor) belongs to the tocEntry/pagerefAnchor
  // path — capturing it as a cross-reference field would freeze the TOC into
  // un-regenerable frozen references. Matched on the generated form only (`_Toc` + digits,
  // which is what both Word and generateTocDocx emit): a bare `_Toc` prefix would also
  // swallow a hand-made bookmark like `_TocNotes` and strip its editable field. An entry
  // with the number of the chapter before that of the page (2-12) isn't one that we make.
  const numbered = spec.type === "PAGEREF" && before?.kind === "run" && /\S$/.test(before.text);
  if ((spec.type === "REF" || spec.type === "PAGEREF") && isTocBookmark(spec.bookmark) && !numbered) return undefined;
  return addField(instr, parsed.name, spec, ctx);
}

function addField(instruction: string, name: string, spec: FieldSpec | undefined, ctx: ParseCtx): FieldDef {
  const id = `field${ctx.fieldTrack.next.n++}`;
  return (ctx.fieldTrack.registry[id] = { id, instruction, name, kind: "builtin", ...(spec ? { spec } : {}) });
}

function handleFldChar(
  node: XmlNode,
  runProps: IRRunProps,
  out: IRInline[],
  ctx: ParseCtx,
  field: FieldState,
): void {
  const ft = ctx.fieldTrack;
  switch (attr(node, "w:fldCharType")) {
    case "begin":
      field.forms.push({ begin: node, props: runProps, instr: "", controls: ctx.inlineSdtStack.join(), within: withinField(field) });
      field.depth++;
      if (field.depth > 1 && !field.separated) field.instr += "{";
      if (field.depth === 1) {
        field.instr = "";
        field.separated = false;
        field.suppressResult = false;
        field.pagerefAnchor = undefined;
        field.resultFieldId = undefined;
        field.braces = false;
        field.data = [];
      }
      if (!field.separated) {
        const data = el(node, "w:fldData");
        field.data.push(data ? textOf(data) : "");
      }
      if (ctx.trackFields) {
        ft.depth++;
        if (ft.depth === 1) ft.topInstr = "";
      }
      break;
    case "separate": {
      const form = field.forms.at(-1);
      if (form) form.start ??= out.length;
      if (ctx.trackFields && ft.depth === 1) openToc(ft);
      if (field.depth !== 1) {
        // What a field in the instruction of another one said isn't text of the document.
        if (!field.separated) field.suppressResult = true;
        break;
      }
      field.separated = true;
      field.resultStart = out.length;
      field.suppressResult = false;
      if (isToc(field.instr)) {
        field.depth = 0; // the fields of its first entry are read like those of the others
        break;
      }
      // Citations are objects wherever they stand, since each counts in the numbering.
      field.resultFieldId = mergeField(field.instr, ctx) ?? citationField(field.instr, field.forms.at(-1)?.begin, ctx);
      if (field.resultFieldId) break;
      // Built-in inline field → a field object (body only; bands keep the token
      // path below for back-compat). PAGE/NUMPAGES emit a tagged {page}/{pages}
      // token; DATE/TIME/IF keep their cached result runs, tagged via resultFieldId.
      if (ctx.trackFields) {
        const inline = inlineField(field.instr, ctx, out.at(-1));
        if (inline) {
          const token = pageTokenFor(inline.spec!);
          if (token) {
            out.push({ kind: "run", text: token, props: runProps, fieldId: inline.id });
            field.suppressResult = true;
          } else {
            field.resultFieldId = inline.id;
          }
          break;
        }
      }
      const token = ctx.fieldTokens ? fieldToken(field.instr, ctx) : undefined;
      if (token) {
        out.push({ kind: "run", props: runProps, ...token });
        field.suppressResult = true; // the cached result would duplicate the token
      } else field.resultFieldId = (field.kept = keptField(field.instr, field.forms.at(-1)?.begin, ctx, !!field.braces, field.data))?.id;
      break;
    }
    case "end":
      if (ctx.trackFields && ft.depth > 0) {
        if (ft.depth === 1) {
          openToc(ft); // one with no `separate` (no cached result)
          ft.openToc = null; // markToc stays set for this block
          ft.topInstr = "";
        }
        ft.depth--;
      }
      if (field.depth > 0) field.depth--;
      if (field.depth > 0 && !field.separated) {
        field.instr += "}";
        field.suppressResult = false;
      }
      if (field.kept) field.pagerefAnchor = undefined; // that of a link within its result
      if (field.depth === 0) {
        if (ctx.open) {
          if (out.length === 0) ctx.open.def.endsAfter = true;
          tagResult(ctx.open.def, out, 0);
          endOpen(ctx, true);
          field.kept = undefined;
        }
        const merge = field.separated ? field.resultFieldId : mergeField(field.instr, ctx);
        const start = field.separated ? field.resultStart! : out.length;
        if (merge) {
          showMergeField(merge, out, start, runProps, ctx);
          spaceBefore(merge, out, start, ctx);
        }
        const button = /^\s*MACROBUTTON\s+\S+\s+(.*\S)/i.exec(field.instr)?.[1];
        if (out.length === start && !field.suppressResult && !merge) {
          if (button) out.push({ kind: "run", text: button, props: runProps });
          else if (/^\s*(?:EQ|SYMBOL|LISTNUM|AUTONUM\w*)\b/i.test(field.instr)) ctx.warnings.add("field-not-shown", "Some fields whose text Word works out itself (old equations, symbols, numbers) can't be shown.");
        }
        // Field without a "separate" (no cached result): emit the token now.
        if (!field.suppressResult) {
          const token = ctx.fieldTokens && !field.kept && !merge ? fieldToken(field.instr, ctx) : undefined;
          if (token) out.push({ kind: "run", props: runProps, ...token });
          else if (!field.separated && !merge) field.kept = keptField(field.instr, field.forms.at(-1)?.begin, ctx, !!field.braces, field.data);
          if (field.kept) closeKept(field.kept, out, start, runProps, ctx);
        }
        field.kept = undefined;
        field.instr = "";
        field.suppressResult = false;
        field.pagerefAnchor = undefined;
        field.resultFieldId = undefined;
      }
      {
        const form = field.forms.pop();
        if (form) {
          tagLink(form.instr, out, form.start, ctx);
          closeForm(form, out, ctx, field);
        }
      }
      break;
  }
}

// ---------------------------------------------------------------------------
// Images

/** Decode a w:sym/@w:char hex code point to its glyph. Word stores symbol-font
 *  glyphs in the Private-Use range (e.g. "F0E0"); we render that code point in the
 *  symbol font. Falls back to a replacement char for an unparseable code. */
function symbolGlyph(charHex: string): string {
  const cp = parseInt(charHex, 16);
  // Guard the full valid range — String.fromCodePoint throws RangeError above
  // 0x10FFFF, so a malformed w:char must fall back instead of aborting the import.
  return Number.isFinite(cp) && cp > 0 && cp <= 0x10ffff ? String.fromCodePoint(cp) : "�";
}

const OBJECTS: Record<string, string> = { chart: "Chart", chartex: "Chart", diagram: "SmartArt" };

/** An element as XML, with what was declared for the whole document and it needs. */
function standalone(node: XmlNode, namespaces: Namespaces): string | undefined {
  const found = xmlOf(node, new Set([...DRAWING_NS, ...namespaces.keys()]));
  const needed = found ? [...namespaces].filter(([prefix]) => !DRAWING_NS.has(prefix) && new RegExp(`[<\\s]${prefix.replace(/[.-]/g, "\\$&")}:`).test(found)) : [];
  // A function: in a replacement string a "$" of the document would be read as a pattern.
  return found?.replace(`<${node.tagName}`, () => `<${node.tagName}${needed.map(([prefix, uri]) => ` xmlns:${prefix}="${uri.replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;")}"`).join("")}`);
}

/** The program of an object by its ProgID, such as Equation.DSMT4. */
const PROGRAMS: [RegExp, string][] = [
  [/^Equation\.DSMT/i, "Formula (MathType)"], [/^Equation\b/i, "Formula (Equation Editor)"], [/^ChemDraw/i, "Formula (ChemDraw)"], [/^Excel\.Chart/i, "Chart (Excel)"],
  [/^Excel/i, "Table (Excel)"], [/^Word/i, "Document (Word)"], [/^PowerPoint/i, "Slides (PowerPoint)"], [/^Visio/i, "Drawing (Visio)"], [/^PBrush/i, "Picture (Paint)"],
  [/^Acro/i, "Document (PDF)"], [/^Package/i, "File"],
];

/** On an object that a tracked change took out (review/ooxml/importReview.ts). */
export const WENT = "cwWent";
const ADDRESS = /^(?:[^:]+:)?(?:src|href|althref)$/i;
const inFields = (node: XmlNode): string => node.children.map((c) => (typeof c === "string" ? "" : /(?:^|:)instrText$/.test((c as XmlNode).tagName) ? textOf(c as XmlNode) : `${attr(c as XmlNode, "w:instr") ?? ""}${inFields(c as XmlNode)}`)).join("");
/** An object without the addresses that its sender chose and Word would go to, by itself or at a
 *  click: of its pictures and shapes, and in fields. Neither has it other files that would be read into its text. What
 *  it has in this file stays, and so do links to places in the document. */
function withoutAddresses(object: XmlNode): { node: XmlNode; led: boolean } {
  let led = false;
  // Word can have a field's code in any number of pieces.
  const fields = /[\\/]\s*[\\/]|\bfile:/i.test(inFields(object));
  const gone = (is: boolean): boolean => ((led ||= is), is);
  const strip = (node: XmlNode): XmlNode => ({
    ...node,
    attributes: Object.fromEntries(Object.entries(node.attributes)
      .filter(([name, value]) => !gone(ADDRESS.test(name) && !name.startsWith("xmlns:") && !/^\s*(?:#|$)/.test(value ?? "")))
      .map(([name, value]) => [name, fields && gone(name === "w:instr") ? "" : value])),
    children: node.children
      .filter((c) => typeof c === "string" || !gone(/(?:^|:)altChunk$/.test((c as XmlNode).tagName) || (fields && /(?:^|:)instrText$/.test((c as XmlNode).tagName))))
      .map((c) => (typeof c === "string" ? c : strip(c as XmlNode))),
  });
  return { node: strip(object), led };
}

/** An object of another program. */
function parseEmbedded({ ...node }: XmlNode, ctx: ParseCtx): { root: MathRow; object: NonNullable<Extract<IRInline, { kind: "mathInline" }>["object"]> } | undefined {
  const ole = findDeep(node, "o:OLEObject");
  if (!ole) return undefined;
  const { [WENT]: went, ...attributes } = node.attributes;
  node.attributes = attributes;
  const id = attr(ole, "ProgID") ?? "";
  const label = PROGRAMS.find(([like]) => like.test(id))?.[1] ?? (id ? `Object (${id.split(".")[0]})` : "Object");
  const { node: own, led } = withoutAddresses(node);
  // A bookmark has its name once in a document, and an object can be copied.
  const xml = standalone(own, ctx.namespaces)?.replace(/<w:bookmark(?:Start|End)\b[^>]*\/>/g, "");
  if (!xml) return undefined;
  // The outermost shape has its size, or the object itself in twips.
  const shape = children(node).find((c) => /^v:(?:shape|group|rect)$/.test(c.tagName));
  const size = (side: "width" | "height", twips: string): number => vmlLengthToEmu(vmlStyle(shape)[side]) ?? (numAttr(node, twips) ?? 0) * 635;
  const relId = attr(findDeep(node, "v:imagedata") ?? node, "r:id");
  const [widthEmu, heightEmu] = [size("width", "w:dxaOrig"), size("height", "w:dyaOrig")];
  return {
    root: { type: "row", children: [{ type: "text", text: label }] },
    object: { xml, widthEmu, heightEmu, ...(led ? { led } : {}), ...(relId && !went ? { picture: { kind: "image", relId, anchored: false, widthEmu, heightEmu } } : {}) },
  };
}

/** A drawing that isn't understood but can be put back as it was. */
function parseObject(drawing: XmlNode, container: XmlNode, namespaces: Namespaces): IRDrawing | undefined {
  const data = findDeep(container, "a:graphicData");
  const label = OBJECTS[(data && attr(data, "uri"))?.split("/").at(-1) ?? ""];
  const xml = label && standalone(drawing, namespaces);
  if (!xml) return undefined;
  const extent = el(container, "wp:extent");
  const alt = attr(el(container, "wp:docPr") ?? container, "descr");
  return { kind: "object", label: label!, xml, widthEmu: numAttr(extent, "cx") ?? 0, heightEmu: numAttr(extent, "cy") ?? 0, ...(alt ? { alt } : {}) };
}

/** DrawingML: w:drawing → wp:inline|wp:anchor → … → a:blip r:embed. The exact
 *  nesting varies by producer, so the blip is found by deep search. */
function parseDrawing(drawing: XmlNode, ctx: ParseCtx): IRDrawing | undefined {
  const anchor = el(drawing, "wp:anchor");
  const container = el(drawing, "wp:inline") ?? anchor;
  if (!container) return undefined;
  // A grouped-shapes container (…/wordprocessingGroup → wpg:wgp) — a wps:wsp lives
  // INSIDE it, so this must be checked BEFORE the plain-shape branch below or the
  // group's first child would be mistaken for a standalone shape.
  const wgp = findDeep(container, "wpg:wgp");
  if (wgp) {
    const group = parseShapeGroupDrawing(wgp, container, anchor, ctx);
    if (group) return group;
    ctx.warnings.add("shape-skipped", "A grouped drawing without any supported member shapes was skipped.");
    return undefined;
  }
  // A DrawingML preset shape (…/wordprocessingShape → wps:wsp) has no a:blip. Parse
  // it before the image path so the images-skipped warning stays narrowed to
  // genuinely unknown drawings.
  const wsp = findDeep(container, "wps:wsp");
  if (wsp) {
    const shape = parseShapeWsp(wsp, container, anchor, ctx);
    if (shape) return shape;
    // Structurally a wps shape but with no geometry we can place (neither a
    // a:prstGeom preset nor a a:custGeom path) — warn instead of dropping it
    // silently, mirroring the image branch's images-skipped warning.
    ctx.warnings.add("shape-skipped", "A drawing shape without a supported geometry (no preset or custom path) was skipped.");
    return undefined;
  }
  const object = parseObject(drawing, container, ctx.namespaces);
  if (object) return object;
  const blip = findDeep(container, "a:blip");
  // r:embed = image bytes packaged inside the docx; r:link = a "Link to File"
  // image whose bytes live outside the package (an http(s) URL or local path,
  // via a TargetMode="External" relationship). Accept either — the media store
  // resolves an external rel to its URL.
  const relId = blip && (attr(blip, "r:embed") ?? attr(blip, "r:link"));
  if (!relId) {
    ctx.warnings.add("images-skipped", "A drawing without an embedded image reference was skipped.");
    return undefined;
  }
  const extent = el(container, "wp:extent");
  const image: IRInline = { kind: "image", relId, anchored: !!anchor };
  const alt = altOf(container);
  if (alt) image.alt = alt;
  // wp14:anchorId/editId — Word's persistent drawing ids, on the inline|anchor container.
  const anchorId = attr(container, "wp14:anchorId");
  if (anchorId) image.anchorId = anchorId;
  const editId = attr(container, "wp14:editId");
  if (editId) image.editId = editId;
  const cx = numAttr(extent, "cx");
  if (cx !== undefined) image.widthEmu = cx;
  const cy = numAttr(extent, "cy");
  if (cy !== undefined) image.heightEmu = cy;
  // a:srcRect — crop insets in 1/1000 of a percent (so 10% = 10000). Normalize to
  // a 0..1 fraction per edge; skip a degenerate rect (would crop the whole image).
  const srcRect = findDeep(container, "a:srcRect");
  if (srcRect) {
    const inset = (name: string): number => {
      const v = numAttr(srcRect, name);
      return v !== undefined && Number.isFinite(v) ? v / 100000 : 0;
    };
    const crop = { left: inset("l"), top: inset("t"), right: inset("r"), bottom: inset("b") };
    if ((crop.left || crop.top || crop.right || crop.bottom) && crop.left + crop.right < 1 && crop.top + crop.bottom < 1) {
      image.crop = crop;
    }
  }
  // pic spPr a:xfrm@rot — clockwise rotation in 60000ths of a degree → degrees.
  const picSpPr = findDeep(container, "pic:spPr");
  const picRot = numAttr(picSpPr && el(picSpPr, "a:xfrm"), "rot");
  if (picRot !== undefined && picRot !== 0) image.rotationDeg = picRot / 60000;
  if (anchor) applyAnchor(image, anchor, ctx);
  return image;
}

/** a:custGeom → a:pathLst/a:path into a normalized (0–1) ShapePath. Point coords are
 *  divided by the a:path @w/@h design space so the model path is box-independent
 *  (mirrors the exporter's fixed-unit emission). The model only carries move/line/
 *  cubic/close, so unmodeled commands (a:arcTo / a:quadBezTo), malformed segments,
 *  and any a:path beyond the first are dropped — but never silently: a
 *  `custom-path-simplified` warning fires per the importer's warn-don't-drop contract.
 *  Returns undefined when there is no usable path. */
function parseCustGeom(custGeom: XmlNode, ctx: ParseCtx): ShapePath | undefined {
  const pathLst = el(custGeom, "a:pathLst");
  const paths = pathLst ? els(pathLst, "a:path") : [];
  const path = paths[0];
  if (!path) return undefined;
  // Extra sub-paths (a:pathLst with >1 a:path) collapse to the first — flag the loss.
  let simplified = paths.length > 1;
  const w = numAttr(path, "w") ?? 0;
  const h = numAttr(path, "h") ?? 0;
  if (w <= 0 || h <= 0) return undefined; // no design space to normalize against
  const ptOf = (node: XmlNode): { x: number; y: number } => ({
    x: (numAttr(node, "x") ?? 0) / w,
    y: (numAttr(node, "y") ?? 0) / h,
  });
  const segments: ShapePathSegment[] = [];
  for (const cmd of children(path)) {
    switch (cmd.tagName) {
      case "a:moveTo": {
        const p = el(cmd, "a:pt");
        if (p) segments.push({ type: "moveTo", ...ptOf(p) });
        else simplified = true;
        break;
      }
      case "a:lnTo": {
        const p = el(cmd, "a:pt");
        if (p) segments.push({ type: "lineTo", ...ptOf(p) });
        else simplified = true;
        break;
      }
      case "a:cubicBezTo": {
        const pts = els(cmd, "a:pt");
        if (pts.length === 3) {
          const c1 = ptOf(pts[0]!), c2 = ptOf(pts[1]!), end = ptOf(pts[2]!);
          segments.push({ type: "cubicBezierTo", x1: c1.x, y1: c1.y, x2: c2.x, y2: c2.y, x: end.x, y: end.y });
        } else {
          simplified = true; // a cubic needs exactly 3 control/end points
        }
        break;
      }
      case "a:close":
        segments.push({ type: "close" });
        break;
      default:
        // a:arcTo / a:quadBezTo or any other command the model can't represent.
        simplified = true;
    }
  }
  if (simplified) {
    ctx.warnings.add(
      "custom-path-simplified",
      "A freeform shape's custom geometry used path commands we don't model (arcs, quadratic Béziers, malformed segments, or multiple sub-paths) — they were simplified out.",
    );
  }
  return segments.length > 0 ? { segments } : undefined;
}

/** The geometry/style props shared by a leaf shape and a group member: a:prstGeom
 *  (preset + a:avLst adjust) or a:custGeom (freeform path), a:xfrm@rot rotation,
 *  spPr's direct fill, the a:ln outline (+ a:prstDash), and the wps:txbx text body.
 *  Size and anchor/position are the caller's concern (they differ for a top-level
 *  shape vs a group child). Returns undefined when there's no geometry at all. */
interface WspCore {
  preset: string;
  adjust?: Record<string, number>;
  custom?: ShapePath;
  rotationDeg?: number;
  fill?: ShapeFill;
  stroke?: { color: string; widthPt: number; dash?: string } | { none: true };
  text?: IRBlock[];
  body?: TextBodyProps;
}

type TextBodyProps = Pick<ShapeTextBody, "insetsPx" | "anchor">;
const INSET_SIDES = ["left", "top", "right", "bottom"] as const;

/** Margins and vertical place of a text box, from the four margins as EMU (undefined = the file
 *  says nothing). A margin is at most as wide as Word's largest page. */
function textBodyProps(emu: (number | undefined)[], anchor: ShapeTextBody["anchor"]): TextBodyProps {
  const insetsPx: NonNullable<ShapeTextBody["insetsPx"]> = {};
  INSET_SIDES.forEach((side, i) => {
    const v = emu[i];
    if (v !== undefined && Number.isFinite(v)) insetsPx[side] = Math.max(-20_116_800, Math.min(20_116_800, v)) / 9525;
  });
  return { ...(Object.keys(insetsPx).length > 0 ? { insetsPx } : {}), ...(anchor ? { anchor } : {}) };
}

/** The theme that the colors of shapes refer to. Set for each document. */
let drawingTheme = EMPTY_THEME;
export const setDrawingTheme = (theme: Theme): void => {
  drawingTheme = theme;
};

function parseWspCore(wsp: XmlNode, ctx: ParseCtx): WspCore | undefined {
  const spPr = el(wsp, "wps:spPr");
  const prstGeom = spPr && el(spPr, "a:prstGeom");
  const prst = prstGeom && attr(prstGeom, "prst");
  const custGeom = spPr && el(spPr, "a:custGeom");
  if (!prst && !custGeom) return undefined; // no geometry → not a shape we can place
  // A custom geometry has no preset; keep a "rect" fallback so the box still maps.
  const core: WspCore = { preset: prst ?? "rect" };
  // a:custGeom → a:pathLst/a:path: the freeform path, normalized to 0–1 fractions of
  // the box (dividing point coords by the a:path @w/@h design space). Mirrors #220.
  if (custGeom) {
    const custom = parseCustGeom(custGeom, ctx);
    if (custom) core.custom = custom;
  }
  // a:avLst → a:gd @name/@fmla="val N": the parametric adjust handles, kept raw.
  const avLst = prstGeom && el(prstGeom, "a:avLst");
  if (avLst) {
    const adjust: Record<string, number> = {};
    for (const gd of els(avLst, "a:gd")) {
      const name = attr(gd, "name");
      const fmla = attr(gd, "fmla");
      const m = fmla?.match(/^val\s+(-?\d+)$/);
      if (name && m) adjust[name] = Number(m[1]);
      else ctx.warnings.add("shape-handle", "Handles of shapes that are given as a formula got their usual value.");
    }
    if (Object.keys(adjust).length > 0) core.adjust = adjust;
  }
  // a:xfrm@rot — clockwise rotation in 60000ths of a degree → degrees.
  const rot = numAttr(spPr && el(spPr, "a:xfrm"), "rot");
  if (rot !== undefined && rot !== 0) core.rotationDeg = rot / 60000;
  const solid = (parent: XmlNode): string | undefined => drawingColor(el(parent, "a:solidFill"), drawingTheme);
  // What the shape doesn't say itself, its style does: a line or fill of the theme, by number, and its color.
  const style = el(wsp, "wps:style");
  const [lnRef, fillRef] = [style && el(style, "a:lnRef"), style && el(style, "a:fillRef")];
  const refersToNone = (ref: XmlNode): boolean => attr(ref, "idx") === "0";
  if (spPr) {
    // Fill: spPr's DIRECT solidFill/noFill (never descend into a:ln's fill).
    const fillVal = solid(spPr);
    const gradFill = el(spPr, "a:gradFill");
    const gradient = gradFill && gradientFill(gradFill, drawingTheme);
    if (gradFill && !gradient?.gradient) ctx.warnings.add("shape-gradient", "Gradients that this editor can't read became one color, or none.");
    if (fillVal) core.fill = { color: fillVal };
    else if (gradient) core.fill = gradient;
    else if (el(spPr, "a:noFill")) core.fill = { none: true };
    else if (fillRef && !children(spPr).some((c) => /^a:\w+Fill$/.test(c.tagName))) {
      const color = drawingColor(fillRef, drawingTheme);
      if (refersToNone(fillRef)) core.fill = { none: true };
      else if (color) core.fill = { color };
    }
    // Outline: a:ln → noFill (no outline) or solidFill (color) with @w (EMU) width
    // and an optional a:prstDash@val dash preset.
    const ln = el(spPr, "a:ln");
    if (ln || lnRef) {
      const own = ln && solid(ln);
      const color = own ?? (lnRef && drawingColor(lnRef, drawingTheme));
      if ((ln && el(ln, "a:noFill")) || (!own && lnRef && refersToNone(lnRef))) {
        core.stroke = { none: true };
      } else if (color) {
        const w = numAttr(ln, "w") ?? (lnRef && drawingTheme.lineWidths?.[(numAttr(lnRef, "idx") ?? 0) - 1]);
        const stroke: { color: string; widthPt: number; dash?: string } = { color, widthPt: w !== undefined ? w / 12700 : 1 };
        const prstDash = ln && el(ln, "a:prstDash");
        const dash = prstDash && attr(prstDash, "val");
        if (dash) stroke.dash = dash;
        core.stroke = stroke;
      }
    }
  }
  // Text box body: wps:txbx → w:txbxContent holds a block flow (paragraphs).
  // Parse it as a fresh block container (like a table cell) so any surrounding
  // field/control tracking never leaks into the nested paragraphs.
  const txbxContent = el(wsp, "wps:txbx") && el(el(wsp, "wps:txbx")!, "w:txbxContent");
  if (txbxContent) {
    const savedBlockStack = ctx.blockSdtStack;
    const savedTrackFields = ctx.trackFields;
    ctx.blockSdtStack = [];
    ctx.trackFields = false;
    const blocks = walkStory(children(txbxContent), ctx);
    ctx.blockSdtStack = savedBlockStack;
    ctx.trackFields = savedTrackFields;
    if (blocks.length > 0) {
      core.text = blocks;
      const bodyPr = el(wsp, "wps:bodyPr");
      const anchor = bodyPr && attr(bodyPr, "anchor");
      core.body = textBodyProps(
        ["lIns", "tIns", "rIns", "bIns"].map((name) => numAttr(bodyPr, name)),
        anchor === "ctr" || anchor === "b" || anchor === "just" || anchor === "dist" ? anchor : "t",
      );
    }
  }
  return core;
}

/** DrawingML preset shape: wps:wsp → wps:spPr (a:prstGeom, a:solidFill/a:noFill,
 *  a:ln). Size comes from the container's wp:extent (like an image). The spPr's
 *  DIRECT fill is the shape fill; a:ln carries the outline (its own nested fill). */
function parseShapeWsp(
  wsp: XmlNode,
  container: XmlNode,
  anchor: XmlNode | undefined,
  ctx: ParseCtx,
): Extract<IRInline, { kind: "shape" }> | undefined {
  const core = parseWspCore(wsp, ctx);
  if (!core) return undefined;
  const shape: Extract<IRInline, { kind: "shape" }> = { kind: "shape", ...core };
  const extent = el(container, "wp:extent");
  const cx = numAttr(extent, "cx");
  if (cx !== undefined) shape.widthEmu = cx;
  const cy = numAttr(extent, "cy");
  if (cy !== undefined) shape.heightEmu = cy;
  if (anchor) applyAnchor(shape, anchor, ctx);
  applyDrawingIds(shape, container);
  return shape;
}

/** wps:wsp / wpg:grpSp @a:xfrm a:off/a:ext — a group member's local rect in the
 *  child coordinate space (EMU). Absent → 0. */
function xfrmRect(spPr: XmlNode | undefined): { xEmu: number; yEmu: number; cxEmu: number; cyEmu: number } {
  const xfrm = spPr && el(spPr, "a:xfrm");
  const off = xfrm && el(xfrm, "a:off");
  const ext = xfrm && el(xfrm, "a:ext");
  return {
    xEmu: numAttr(off, "x") ?? 0,
    yEmu: numAttr(off, "y") ?? 0,
    cxEmu: numAttr(ext, "cx") ?? 0,
    cyEmu: numAttr(ext, "cy") ?? 0,
  };
}

/** wpg:grpSpPr / a:xfrm — a group's own extent + child coordinate space
 *  (a:chOff / a:chExt), all in EMU. */
function parseGroupXfrm(wgp: XmlNode): { off: { x: number; y: number }; ext: { cx: number; cy: number }; chOff: { x: number; y: number }; chExt: { cx: number; cy: number }; rotDeg?: number } {
  const grpSpPr = el(wgp, "wpg:grpSpPr");
  const xfrm = grpSpPr && el(grpSpPr, "a:xfrm");
  const off = xfrm && el(xfrm, "a:off");
  const ext = xfrm && el(xfrm, "a:ext");
  const chOff = xfrm && el(xfrm, "a:chOff");
  const chExt = xfrm && el(xfrm, "a:chExt");
  const rot = numAttr(xfrm, "rot");
  return {
    off: { x: numAttr(off, "x") ?? 0, y: numAttr(off, "y") ?? 0 },
    ext: { cx: numAttr(ext, "cx") ?? 0, cy: numAttr(ext, "cy") ?? 0 },
    chOff: { x: numAttr(chOff, "x") ?? 0, y: numAttr(chOff, "y") ?? 0 },
    chExt: { cx: numAttr(chExt, "cx") ?? 0, cy: numAttr(chExt, "cy") ?? 0 },
    ...(rot !== undefined && rot !== 0 ? { rotDeg: rot / 60000 } : {}),
  };
}

/** A grouped-shapes container (wpg:wgp / wpg:grpSp): its child coordinate space and
 *  its member drawings (leaf wps:wsp shapes and nested wpg:grpSp groups). Returns
 *  undefined when no member has a supported geometry. */
function parseShapeGroupData(wgp: XmlNode, ctx: ParseCtx): IRShapeGroup | undefined {
  const xf = parseGroupXfrm(wgp);
  const kids: IRShapeChild[] = [];
  for (const node of children(wgp)) {
    if (node.tagName === "wps:wsp") {
      const core = parseWspCore(node, ctx);
      if (!core) continue;
      const rect = xfrmRect(el(node, "wps:spPr"));
      kids.push({ xEmu: rect.xEmu, yEmu: rect.yEmu, widthEmu: rect.cxEmu, heightEmu: rect.cyEmu, ...core });
    } else if (node.tagName === "wpg:grpSp") {
      const nested = parseShapeGroupData(node, ctx);
      if (!nested) continue;
      // A nested group's own a:xfrm carries its rect (a:off/a:ext) AND its rotation
      // (a:xfrm@rot) — read both so a rotated nested group round-trips.
      const gx = parseGroupXfrm(node);
      // A nested group is a member shape whose geometry is the group; carry a rect +
      // a placeholder preset so mapShape treats it as a (nested) group container.
      kids.push({
        xEmu: gx.off.x, yEmu: gx.off.y, widthEmu: gx.ext.cx, heightEmu: gx.ext.cy,
        preset: "rect", group: nested,
        ...(gx.rotDeg !== undefined ? { rotationDeg: gx.rotDeg } : {}),
      });
    }
  }
  if (kids.length === 0) return undefined;
  return {
    childOffXEmu: xf.chOff.x,
    childOffYEmu: xf.chOff.y,
    childExtXEmu: xf.chExt.cx,
    childExtYEmu: xf.chExt.cy,
    children: kids,
  };
}

/** Top-level grouped shapes: wp:inline|wp:anchor → …/wordprocessingGroup → wpg:wgp.
 *  Becomes a block-level ShapeBlock whose `group` carries the members. Size comes
 *  from the container's wp:extent (like a shape/image); anchor + wp14 ids mirror the
 *  leaf-shape path. */
function parseShapeGroupDrawing(
  wgp: XmlNode,
  container: XmlNode,
  anchor: XmlNode | undefined,
  ctx: ParseCtx,
): Extract<IRInline, { kind: "shape" }> | undefined {
  const group = parseShapeGroupData(wgp, ctx);
  if (!group) return undefined;
  // The container is a rect box; its preset is a placeholder (never painted — the
  // paint layer draws the children when `group` is present).
  const shape: Extract<IRInline, { kind: "shape" }> = { kind: "shape", preset: "rect", group };
  const extent = el(container, "wp:extent");
  const cx = numAttr(extent, "cx");
  if (cx !== undefined) shape.widthEmu = cx;
  const cy = numAttr(extent, "cy");
  if (cy !== undefined) shape.heightEmu = cy;
  // The group's a:xfrm@rot (wpg:grpSpPr) — a rotated group must round-trip its
  // rotation onto the container (mapped to ShapeBlock.rotation, re-emitted on export).
  const rotDeg = parseGroupXfrm(wgp).rotDeg;
  if (rotDeg !== undefined) shape.rotationDeg = rotDeg;
  if (anchor) applyAnchor(shape, anchor, ctx);
  applyDrawingIds(shape, container);
  return shape;
}

/** wp:anchor → the wrap/float props of a picture, a shape or a group. */
function applyAnchor(drawing: Extract<IRInline, { kind: "image" | "shape" }>, anchor: XmlNode, ctx: ParseCtx): void {
  drawing.anchored = true;
  const ap = parseAnchorProps(anchor);
  drawing.anchorWrap = ap.wrap;
  if (ap.align) drawing.anchorAlign = ap.align;
  const kept = keepAnchor(anchor);
  if (kept) drawing.anchorXml = kept;
  if (ap.float) drawing.anchorFloat = ap.float;
  else if (ap.unsupported) {
    const what = drawing.kind === "image" ? "images" : "shapes";
    ctx.warnings.add(`${what}-anchored`, `Some floating ${what} (overlapping or top-and-bottom wrap) were placed in the text flow.`);
  }
}

/** The drawing's alternative text. */
const altOf = (container: XmlNode): string | undefined => attr(el(container, "wp:docPr") ?? container, "descr") || undefined;

/** wp14:anchorId / wp14:editId on the wp:inline|wp:anchor container — preserved verbatim. */
function applyDrawingIds(shape: Extract<IRInline, { kind: "shape" }>, container: XmlNode): void {
  const anchorId = attr(container, "wp14:anchorId");
  if (anchorId) shape.anchorId = anchorId;
  const editId = attr(container, "wp14:editId");
  if (editId) shape.editId = editId;
  const alt = altOf(container);
  if (alt) shape.alt = alt;
}

/** Legacy VML (w:pict), still produced for some content and the only shape markup
 *  in pre-DrawingML (Word 2003-era) documents. Two flavours are recognized:
 *   • a picture — v:shape → v:imagedata r:id (checked first; unchanged behaviour);
 *   • a drawn shape / text box — v:rect|v:roundrect|v:oval|v:line|v:shape, mapped
 *     read-only into the SAME `kind:"shape"` IR the DrawingML wps path emits
 *     (export always re-emits modern DrawingML — see parseVmlShape). */
function parseVmlPict(pict: XmlNode, ctx: ParseCtx): IRDrawing | undefined {
  const watermark = ctx.watermarks && parseWatermark(pict);
  if (watermark) {
    ctx.watermarks!.push(watermark);
    return undefined;
  }
  const imagedata = findDeep(pict, "v:imagedata");
  const relId = imagedata && attr(imagedata, "r:id");
  if (relId) {
    if (findDeep(pict, "o:OLEObject")) ctx.warnings.add("embedded-skipped", EMBEDDED_SKIPPED);
    const image: IRInline = { kind: "image", relId, anchored: false };
    const shape = findDeep(pict, "v:shape");
    const w = vmlLengthToEmu(vmlStyle(shape)["width"]);
    if (w !== undefined) image.widthEmu = w;
    const h = vmlLengthToEmu(vmlStyle(shape)["height"]);
    if (h !== undefined) image.heightEmu = h;
    const anchor = shape && vmlAnchor(pict, shape);
    if (anchor) applyAnchor(image, anchor, ctx);
    return image;
  }
  const shape = parseVmlShape(pict, ctx);
  if (shape) return shape;
  // Neither a picture nor a recognized drawn shape — the pict carries content we
  // don't model (WordArt, a group we can't place, an OLE preview, …). Warn once
  // rather than dropping it silently.
  ctx.warnings.add("pict-skipped", "A legacy VML drawing that isn't a picture or a recognized shape was skipped.");
  return undefined;
}

/** A content control Word puts around a watermark from its gallery. */
const holdsWatermark = (sdt: XmlNode): boolean => {
  const gallery = findDeep(sdt, "w:docPartGallery");
  return !!gallery && attr(gallery, "w:val") === "Watermarks";
};

/** Word's watermark, known by the name it gives the shape, or, as Word leaves it out of the
 *  copies it makes for further sections, by its place: behind the text, in the middle. */
function parseWatermark(pict: XmlNode): IRWatermark | undefined {
  const shape = findDeep(pict, "v:shape");
  if (!shape) return undefined;
  const style = vmlStyle(shape);
  const inTheMiddle = ["horizontal", "vertical"].every((d) => style[`mso-position-${d}`] === "center" && style[`mso-position-${d}-relative`] === "margin");
  if (!/PowerPlusWaterMarkObject|WordPictureWatermark/i.test(attr(shape, "id") ?? "") && !(inTheMiddle && Number(style["z-index"]) < 0)) return undefined;
  const size = { widthEmu: vmlLengthToEmu(style["width"]) ?? 0, heightEmu: vmlLengthToEmu(style["height"]) ?? 0 };
  const image = findDeep(shape, "v:imagedata");
  const relId = image && attr(image, "r:id");
  if (relId) return { ...size, kind: "picture", relId, washout: attr(image, "blacklevel") !== undefined };
  const path = findDeep(shape, "v:textpath");
  const text = path && attr(path, "string");
  if (!text) return undefined;
  const font = vmlStyle(path);
  const fill = findDeep(shape, "v:fill");
  const opacity = (fill && attr(fill, "opacity")) || "1";
  const out: IRWatermark = {
    ...size,
    kind: "text",
    text,
    bold: /bold|[6-9]00/.test(font["font-weight"] ?? ""),
    italic: font["font-style"] === "italic",
    opacity: opacity.endsWith("f") ? parseFloat(opacity) / 65536 : opacity.endsWith("%") ? parseFloat(opacity) / 100 : Number(opacity),
    rotated: (Number.parseFloat(style["rotation"] ?? "0") || 0) % 360 !== 0,
  };
  const family = font["font-family"]?.split(",")[0]!.replace(/["']/g, "").trim();
  if (family) out.fontFamily = family;
  const fontSize = vmlLengthToEmu(font["font-size"]);
  if (fontSize !== undefined) out.fontSizeEmu = fontSize;
  const color = vmlColor(attr(shape, "fillcolor"));
  if (color) out.color = color;
  return out;
}

// ---------------------------------------------------------------------------
// Legacy VML drawn shapes (import-only; export always emits DrawingML wps)

/** Parse a VML style="k:v;…" declaration list into a lookup (keys lower-cased). */
function vmlStyle(node: XmlNode | undefined): Record<string, string> {
  const out: Record<string, string> = {};
  for (const decl of (node ? attr(node, "style") ?? "" : "").split(";")) {
    const i = decl.indexOf(":");
    if (i < 0) continue;
    const k = decl.slice(0, i).trim().toLowerCase();
    if (k) out[k] = decl.slice(i + 1).trim();
  }
  return out;
}

const EMU_PER = { pt: 12700, px: 9525, in: 914400, cm: 360000, mm: 36000, pc: 152400 } as const;

/** A VML/CSS length ("72pt", "1in", "96px", ".5cm", bare number) → EMU. Bare
 *  numbers default to points — the unit Word emits for w:pict style width/height. */
function vmlLengthToEmu(raw: string | undefined): number | undefined {
  const m = raw?.trim().match(/^(-?[\d.]+)(pt|px|in|cm|mm|pc)?$/);
  if (!m) return undefined;
  const n = Number(m[1]);
  if (!Number.isFinite(n)) return undefined;
  return Math.round(n * (m[2] ? EMU_PER[m[2] as keyof typeof EMU_PER] : EMU_PER.pt));
}

/** A handful of CSS/VML named colours (legacy docs mostly use hex; cover the
 *  common words so a `fillcolor="red"` still maps). */
const VML_NAMED_COLORS: Record<string, string> = {
  black: "000000", white: "ffffff", red: "ff0000", green: "008000", lime: "00ff00",
  blue: "0000ff", yellow: "ffff00", gray: "808080", grey: "808080", silver: "c0c0c0",
};

/** A VML colour attribute → "#rrggbb". Accepts "#RRGGBB", "#RGB", a named colour,
 *  and Word's "#rrggbb [theme-index]" form (takes the leading token). */
function vmlColor(raw: string | undefined): string | undefined {
  const tok = raw?.trim().split(/\s+/)[0];
  if (!tok) return undefined;
  const named = VML_NAMED_COLORS[tok.toLowerCase()];
  let hex = tok.startsWith("#") ? tok.slice(1) : named;
  if (!hex) return undefined;
  if (hex.length === 3) hex = hex.split("").map((c) => c + c).join("");
  return /^[0-9a-fA-F]{6}$/.test(hex) ? `#${hex.toLowerCase()}` : undefined;
}

/** A VML boolean attribute (filled / stroked / …). VML accepts several spellings:
 *  t/true/1/yes/on ⇒ true; f/false/0/no/off ⇒ false; anything else (incl. absent)
 *  ⇒ undefined (leave the caller's default). */
function vmlBool(raw: string | undefined): boolean | undefined {
  const v = raw?.trim().toLowerCase();
  if (v === "t" || v === "true" || v === "1" || v === "yes" || v === "on") return true;
  if (v === "f" || v === "false" || v === "0" || v === "no" || v === "off") return false;
  return undefined;
}

/** MSO shape-type numbers (v:shape @o:spt, or the `_tNNN` suffix of a shapetype
 *  @type reference) → the DrawingML preset the model draws. Unlisted → rect. */
const VML_SPT_PRESET: Record<string, string> = {
  "1": "rect", "2": "roundRect", "3": "ellipse", "4": "diamond",
  "5": "triangle", "6": "triangle", "13": "rightArrow", "20": "line",
  "202": "rect", // text box
};

/** The DrawingML preset for a concrete VML element tag (rect/oval/line/…). */
function vmlElementPreset(tagName: string): string | undefined {
  switch (tagName) {
    case "v:rect": return "rect";
    case "v:roundrect": return "roundRect";
    case "v:oval": return "ellipse";
    case "v:line": return "line";
    default: return undefined;
  }
}

/** The VML tags that denote a *drawn* shape instance (a v:shapetype is only a
 *  template, and an image is handled by the v:imagedata branch — neither counts). */
const VML_SHAPE_TAGS = new Set(["v:rect", "v:roundrect", "v:oval", "v:line", "v:shape"]);

/** Count the drawn VML shapes anywhere under a node. >1 means a group (v:group)
 *  or several shapes share one w:pict — we only import the first, so warn. */
function countVmlShapes(node: XmlNode): number {
  let n = 0;
  for (const c of children(node)) {
    if (VML_SHAPE_TAGS.has(c.tagName)) n++;
    n += countVmlShapes(c);
  }
  return n;
}

/** "x,y" VML coordinate pair (from/to on v:line) → [emuX, emuY]. */
function vmlPoint(raw: string | undefined): [number, number] | undefined {
  const parts = raw?.split(",");
  if (!parts || parts.length !== 2) return undefined;
  const x = vmlLengthToEmu(parts[0]);
  const y = vmlLengthToEmu(parts[1]);
  return x === undefined || y === undefined ? undefined : [x, y];
}

const VML_FROM: Record<string, string> = { char: "character", "left-margin-area": "leftMargin", "right-margin-area": "rightMargin", "top-margin-area": "topMargin", "bottom-margin-area": "bottomMargin" };
const VML_WRAP: Record<string, string> = { square: "wrapSquare", tight: "wrapTight", through: "wrapThrough", topAndBottom: "wrapTopAndBottom" };

/** Where a VML drawing floats, as the wp:anchor that Word writes for it now; undefined for one
 *  in the line. In a group it is the group that floats. */
function vmlAnchor(pict: XmlNode, shape: XmlNode): XmlNode | undefined {
  const holder = findDeep(pict, "v:group") ?? shape;
  const style = vmlStyle(holder);
  if (style["position"] !== "absolute") return undefined;
  const wrap = findDeep(pict, "w10:wrap");
  const ends = ["from", "to"].map((end): [number, number] => vmlPoint(attr(holder, end)) ?? [0, 0]);
  const place = (tag: "H" | "V"): string => {
    const [dir, margin, i, text, aligned] = tag === "H" ? (["horizontal", "margin-left", 0, "column", /^(?:left|center|right)$/] as const) : (["vertical", "margin-top", 1, "paragraph", /^(?:top|center|bottom)$/] as const);
    const said = style[`mso-position-${dir}-relative`] ?? (wrap && attr(wrap, tag === "H" ? "anchorx" : "anchory")) ?? "text";
    const relativeFrom = said === "text" ? text : VML_FROM[said] ?? (/^(?:page|margin|line)$/.test(said) ? said : text);
    const align = style[`mso-position-${dir}`] ?? "";
    const where = aligned.test(align) ? `<wp:align>${align}</wp:align>` : `<wp:posOffset>${within(-INT32, INT32, (vmlLengthToEmu(style[margin]) ?? 0) + Math.min(...ends.map((end) => end[i])))}</wp:posOffset>`;
    return `<wp:position${tag} relativeFrom="${relativeFrom}">${where}</wp:position${tag}>`;
  };
  const z = Math.round(Number(style["z-index"]) || 0);
  const kind = VML_WRAP[(wrap && attr(wrap, "type")) ?? ""] ?? "wrapNone";
  const polygon = `<wp:wrapPolygon edited="0"><wp:start x="0" y="0"/><wp:lineTo x="0" y="21600"/><wp:lineTo x="21600" y="21600"/><wp:lineTo x="21600" y="0"/><wp:lineTo x="0" y="0"/></wp:wrapPolygon>`;
  const wrapXml = kind === "wrapSquare" ? `<wp:wrapSquare wrapText="bothSides"/>` : kind === "wrapTight" || kind === "wrapThrough" ? `<wp:${kind} wrapText="bothSides">${polygon}</wp:${kind}>` : `<wp:${kind}/>`;
  return rootEl(
    parseXml(
      `<wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="${within(0, INT32, z < 0 ? z + VML_BEHIND : z)}" behindDoc="${z < 0 ? 1 : 0}" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>${place("H")}${place("V")}${wrapXml}</wp:anchor>`,
      "document.xml",
    ),
    "wp:anchor",
  );
}
/** VML counts what lies behind the text from here down. */
const VML_BEHIND = 503316480;
/** The most that Word reads as a place. */
const INT32 = 2 ** 31 - 1;
const within = (least: number, most: number, n: number): number => Math.max(least, Math.min(most, n));

/** Parse the first recognized VML drawn shape / text box in a w:pict into the
 *  shared `kind:"shape"` IR (geometry + fill + stroke + size + text body + where it floats). */
function parseVmlShape(pict: XmlNode, ctx: ParseCtx): Extract<IRInline, { kind: "shape" }> | undefined {
  // Prefer a concrete primitive; fall back to a generic v:shape (text boxes,
  // typed shapes). A v:shapetype is only a template — never a drawn instance.
  const node =
    findDeep(pict, "v:rect") ?? findDeep(pict, "v:roundrect") ?? findDeep(pict, "v:oval") ??
    findDeep(pict, "v:line") ?? findDeep(pict, "v:shape");
  if (!node) return undefined;
  // A group (or several shapes in one w:pict) flattens to just the first — the
  // model has no VML group container. Surface the loss instead of hiding it.
  if (countVmlShapes(pict) > 1) {
    ctx.warnings.add("vml-group-flattened", "A VML shape group (or multiple VML shapes in one drawing) was found; only the first shape was imported.");
  }

  let preset = vmlElementPreset(node.tagName);
  if (preset === undefined) {
    // v:shape — resolve the MSO shape type from @o:spt, else the `_tNNN` suffix
    // of its @type shapetype reference (Word encodes the spt in the id).
    const spt = attr(node, "o:spt") ?? attr(node, "type")?.match(/_t(\d+)/)?.[1];
    preset = (spt !== undefined && VML_SPT_PRESET[spt]) || "rect";
  }
  const shape: Extract<IRInline, { kind: "shape" }> = { kind: "shape", preset };

  const style = vmlStyle(node);
  let widthEmu = vmlLengthToEmu(style["width"]);
  let heightEmu = vmlLengthToEmu(style["height"]);
  if (node.tagName === "v:line") {
    // A line's box comes from its from/to endpoints; keep a small floor on the
    // degenerate axis of a horizontal/vertical line so the box stays selectable.
    const from = vmlPoint(attr(node, "from")) ?? [0, 0];
    const to = vmlPoint(attr(node, "to")) ?? [0, 0];
    widthEmu ??= Math.max(Math.abs(to[0] - from[0]), EMU_PER.pt);
    heightEmu ??= Math.max(Math.abs(to[1] - from[1]), EMU_PER.pt);
  }
  if (widthEmu !== undefined) shape.widthEmu = widthEmu;
  if (heightEmu !== undefined) shape.heightEmu = heightEmu;

  // Fill: filled off (f/false/0/no/off) ⇒ no fill; else fillcolor (default fill
  // left to the model — VML's default fill is white, which the model draws too).
  const fillColor = vmlColor(attr(node, "fillcolor"));
  if (vmlBool(attr(node, "filled")) === false) shape.fill = { none: true };
  else if (fillColor) shape.fill = { color: fillColor };

  // Stroke: stroked off (f/false/0/no/off) ⇒ no outline; otherwise VML shapes are
  // stroked by default — synthesize the default black 0.75pt border when the
  // markup omits both colour and weight (a bare shape still shows an outline).
  const strokeColor = vmlColor(attr(node, "strokecolor"));
  const strokeWeightEmu = vmlLengthToEmu(attr(node, "strokeweight"));
  if (vmlBool(attr(node, "stroked")) === false) {
    shape.stroke = { none: true };
  } else {
    shape.stroke = { color: strokeColor ?? "#000000", widthPt: strokeWeightEmu !== undefined ? strokeWeightEmu / EMU_PER.pt : 0.75 };
  }

  // Text box body: v:textbox → w:txbxContent (a paragraph flow). Parse it as a
  // fresh block container (like a table cell) so surrounding field/control
  // tracking never leaks into the nested paragraphs — mirrors parseShapeWsp.
  const txbxContent = findDeep(node, "w:txbxContent") ?? findDeep(pict, "w:txbxContent");
  if (txbxContent) {
    const savedBlockStack = ctx.blockSdtStack;
    const savedTrackFields = ctx.trackFields;
    ctx.blockSdtStack = [];
    ctx.trackFields = false;
    const blocks = walkStory(children(txbxContent), ctx);
    ctx.blockSdtStack = savedBlockStack;
    ctx.trackFields = savedTrackFields;
    if (blocks.length > 0) {
      shape.text = blocks;
      // v:textbox@inset is "left,top,right,bottom"; an empty one is Word's own.
      const textbox = findDeep(node, "v:textbox") ?? findDeep(pict, "v:textbox");
      const inset = (textbox && attr(textbox, "inset"))?.split(",") ?? [];
      const place = style["v-text-anchor"] ?? "";
      shape.body = textBodyProps(
        [0, 1, 2, 3].map((i) => vmlLengthToEmu(inset[i]?.trim() || undefined)),
        place.startsWith("middle") ? "ctr" : place.startsWith("bottom") ? "b" : "t",
      );
    }
  } else if (attr(findDeep(node, "v:textpath") ?? node, "string")) ctx.warnings.add("wordart-text", "The text of WordArt can't be shown.");
  const anchor = vmlAnchor(pict, node);
  if (anchor) applyAnchor(shape, anchor, ctx);
  return shape;
}

// ---------------------------------------------------------------------------
// Tables

/** w:trPr → row properties. w:trHeight carries a height (twips) + an hRule
 *  ("auto"/"atLeast"/"exact"). Word reads one without a rule as "atLeast", and writes it so;
 *  "auto" is a pure hint we drop. w:cantSplit and w:tblHeader are
 *  on/off toggles. Returns undefined when no enforceable property is present. */
function parseRowProps(trPr: XmlNode | undefined): IRTableRow["props"] | undefined {
  if (!trPr) return undefined;
  const props: NonNullable<IRTableRow["props"]> = {};
  const trH = el(trPr, "w:trHeight");
  if (trH) {
    const h = numAttr(trH, "w:val");
    const rule = attr(trH, "w:hRule") ?? "atLeast";
    if (h !== undefined && h > 0 && (rule === "atLeast" || rule === "exact")) {
      props.heightTwips = h;
      props.heightRule = rule;
    }
  }
  if (onOff(el(trPr, "w:cantSplit"))) props.cantSplit = true;
  if (onOff(el(trPr, "w:tblHeader"))) props.tblHeader = true;
  const carried = carry(trPr, CARRY.trPr);
  if (carried) props.carried = carried;
  return Object.keys(props).length > 0 ? props : undefined;
}

/** The rows of a table or the cells of a row, also those in something else, with the content
 *  controls around them. */
function partsOf(node: XmlNode, tag: "w:tr" | "w:tc", controls: XmlNode[] = []): { part: XmlNode; controls: XmlNode[] }[] {
  return children(node).flatMap((c) => {
    if (c.tagName === tag) return [{ part: c, controls }];
    if (c.tagName === "w:sdt") return partsOf(el(c, "w:sdtContent") ?? c, tag, [...controls, c]);
    return c.tagName === "w:customXml" || c.tagName === "w:ins" || c.tagName === "w:moveTo" ? partsOf(c, tag, controls) : [];
  });
}

function parseTable(tbl: XmlNode, ctx: ParseCtx): IRTable {
  const place = ctx.tables && tablePlace(ctx.tables.part, ctx.tables.count++);
  const rows: IRTableRow[] = [];
  for (const { part: tr, controls } of partsOf(tbl, "w:tr")) {
    if (controls.length > 0) ctx.warnings.add("sdt-rows", "Content controls around whole table rows were removed. The rows stay.");
    const cells: IRTableCell[] = [];
    for (const { part: tc, controls } of partsOf(tr, "w:tc")) {
      cells.push(parseCell(tc, ctx, controls));
    }
    // What is beyond the last column stays, in the last cell.
    if (cells.length > MAX_COLUMNS) cells[MAX_COLUMNS - 1]!.blocks = cells.splice(MAX_COLUMNS - 1, Infinity, cells[MAX_COLUMNS - 1]!).flatMap((c) => c.blocks);
    const row: IRTableRow = { cells };
    const props = parseRowProps(el(tr, "w:trPr"));
    const exceptions = el(tr, "w:tblPrEx");
    const more = { ...carryContinued(tr), ...carryExceptions(tr, el(tbl, "w:tblPr")) };
    if (props || Object.keys(more).length > 0) row.props = { ...props, ...(Object.keys(more).length > 0 ? { carried: { ...props?.carried, ...more } } : {}) };
    const borders = decodeBorders(exceptions && el(exceptions, "w:tblBorders"));
    if (borders) row.borders = borders;
    const padding = decodeCellMargin(exceptions && el(exceptions, "w:tblCellMar"));
    if (padding) row.cellMarginTwips = padding;
    // Each cell gets a column, and the rest goes to those that ask for more, from the left.
    let left = MAX_COLUMNS - cells.length;
    const grant = (columns: number): number => {
      const got = Math.max(0, Math.min(columns, left));
      left -= got;
      return got;
    };
    const gap = (tag: string): number => grant(numAttr(el(el(tr, "w:trPr") ?? tr, tag), "w:val") ?? 0);
    const before = gap("w:gridBefore");
    if (before) row.gapBefore = before;
    for (const cell of cells) cell.gridSpan = 1 + grant(cell.gridSpan - 1);
    const after = gap("w:gridAfter");
    if (after) row.gapAfter = after;
    rows.push(row);
  }
  const table: IRTable = { kind: "table", rows, ...(place !== undefined ? { place } : {}) };
  const carried = carry(el(tbl, "w:tblPr"), CARRY.tblPr);
  if (carried) table.carried = carried;
  const tblGrid = el(tbl, "w:tblGrid");
  if (tblGrid) {
    const widths = els(tblGrid, "w:gridCol").map((col) => Math.max(0, numAttr(col, "w:w") ?? 0));
    if (widths.some((w) => w > 0)) {
      table.colWidthsTwips = widths;
      table.carried = { ...table.carried, ...carriedGrid(widths), "w:tblLayout": "<w:tblLayout/>", ...carry(el(tbl, "w:tblPr"), CARRY.tableSize) };
    }
  }
  const tblPr = el(tbl, "w:tblPr");
  if (tblPr) {
    const styleId = val(tblPr, "w:tblStyle");
    if (styleId) table.styleId = styleId;
    const look = el(tblPr, "w:tblLook");
    if (look) {
      // Word 2007 has one number for all of them.
      const bits = parseInt(attr(look, "w:val") ?? "0", 16);
      const on = (a: string, bit: number): boolean => { const v = attr(look, a); return v === undefined ? (bits & bit) !== 0 : v === "1" || v === "true"; };
      table.look = {
        firstRow: on("w:firstRow", 0x20),
        lastRow: on("w:lastRow", 0x40),
        firstCol: on("w:firstColumn", 0x80),
        lastCol: on("w:lastColumn", 0x100),
        bandRows: !on("w:noHBand", 0x200),
        bandCols: !on("w:noVBand", 0x400),
      };
    }
    if (el(tblPr, "w:tblBorders")) table.bordersSpecified = true;
    const borders = decodeBorders(el(tblPr, "w:tblBorders"));
    if (borders) table.borders = borders;
    // Tri-state (issue #150): keep an explicit clear (null) so a table-level
    // "No Color" can override the table style's fill through the cascade.
    const shd = decodeShdFill(el(tblPr, "w:shd"));
    if (shd !== undefined) table.shd = shd;
    const cellMar = decodeCellMargin(el(tblPr, "w:tblCellMar"));
    if (cellMar) table.cellMarginTwips = cellMar;
    Object.assign(table, tableSize(el(tblPr, "w:tblLayout"), el(tblPr, "w:tblW")));
    // Table-level alignment (w:jc on tblPr — distinct from a paragraph's w:jc).
    const tblJc = el(tblPr, "w:jc");
    const tblJcVal = tblJc ? attr(tblJc, "w:val") : undefined;
    if (tblJcVal === "center") table.align = "center";
    else if (tblJcVal === "right" || tblJcVal === "end") table.align = "right";
    // w:tblInd — table indent from the leading edge.
    const indent = decodeTableIndent(tblPr);
    if (indent !== undefined) table.indentTwips = indent;
    // w:bidiVisual — RTL visual column order (a CT_OnOff toggle).
    if (onOff(el(tblPr, "w:bidiVisual"))) table.bidiVisual = true;
    // w:tblOverlap — floating-table overlap behavior. "overlap" is Word's default,
    // so only "never" carries information; we still round-trip an explicit "overlap".
    const overlapVal = val(tblPr, "w:tblOverlap");
    if (overlapVal === "never") table.overlap = "never";
    else if (overlapVal === "overlap") table.overlap = "overlap";
    // w:tblCaption / w:tblDescription — accessibility title + alt text.
    const caption = val(tblPr, "w:tblCaption");
    if (caption) table.caption = caption;
    const description = val(tblPr, "w:tblDescription");
    if (description) table.description = description;
  }
  return table;
}

/** Word's tables have at most 63 columns, others have more. A file can say anything, and every
 *  row costs memory for each column. */
const MAX_COLUMNS = 1000;

/** Cell content is a full block story (paragraphs, images, nested tables) —
 *  same walk as the body. */
function parseCell(tc: XmlNode, ctx: ParseCtx, controls: XmlNode[]): IRTableCell {
  const tcPr = el(tc, "w:tcPr");
  const gridSpan = (tcPr && numAttr(el(tcPr, "w:gridSpan"), "w:val")) ?? 1;
  const vMerge = tcPr && el(tcPr, "w:vMerge");

  // Cell content is a fresh block container: any block-level control wrapping the
  // TABLE is carried on the table block itself, so cell blocks must NOT re-inherit
  // it (that would re-wrap every cell on export). Block controls opened INSIDE the
  // cell still nest normally on this reset stack.
  // One around the cell goes around its content.
  const savedBlockStack = ctx.blockSdtStack;
  ctx.blockSdtStack = controls.flatMap((control) => {
    const props = parseSdtPr(el(control, "w:sdtPr"));
    if (!props) return [];
    const sdtId = `sdt${ctx.nextSdt.n++}`;
    ctx.sdts[sdtId] = props;
    return [sdtId];
  });
  const blocks = walkStory(children(tc), ctx);
  ctx.blockSdtStack = savedBlockStack;
  const cell: IRTableCell = { blocks, gridSpan };
  if (vMerge) cell.vMerge = (attr(vMerge, "w:val") ?? "continue") === "continue" ? "continue" : "restart";
  if (tcPr) {
    if (el(tcPr, "w:tcBorders")) cell.bordersSpecified = true;
    const borders = decodeBorders(el(tcPr, "w:tcBorders"));
    if (borders) cell.borders = borders;
    // Tri-state (issue #150): keep an explicit clear (null) so a cell "No Color"
    // overrides the table / table-style fill instead of falling through to it.
    const shd = decodeShdFill(el(tcPr, "w:shd"));
    if (shd !== undefined) cell.shd = shd;
    const cellMar = decodeCellMargin(el(tcPr, "w:tcMar"));
    if (cellMar) cell.marginTwips = cellMar;
    // w:tcW preferred cell width — abs (dxa twips) or pct (fiftieths of a percent).
    const tcW = el(tcPr, "w:tcW");
    const tcWVal = tcW ? numAttr(tcW, "w:w") : undefined;
    if (tcW && tcWVal !== undefined && tcWVal > 0) {
      const tcWType = attr(tcW, "w:type");
      if (tcWType === "pct") cell.preferredWidth = { type: "pct", frac: tcWVal / 5000 };
      else if (tcWType === "dxa" || tcWType === undefined) cell.preferredWidth = { type: "abs", twips: tcWVal };
    }
    // w:vAlign — vertical content alignment. "top" is the default, so we only
    // carry center/bottom (an explicit "top" round-trips as absent).
    const vAlignEl = el(tcPr, "w:vAlign");
    const vAlign = vAlignEl && attr(vAlignEl, "w:val");
    if (vAlign === "center" || vAlign === "bottom") cell.vAlign = vAlign;
    // w:textDirection — text flow direction. "lrTb" is the default (absent).
    const textDir = val(tcPr, "w:textDirection");
    if (textDir === "tbRl" || textDir === "btLr" || textDir === "lrTbV" || textDir === "tbRlV" || textDir === "tbLrV") {
      cell.textDirection = textDir;
    }
    // w:noWrap / w:tcFitText / w:hideMark — CT_OnOff cell toggles.
    if (onOff(el(tcPr, "w:noWrap"))) cell.noWrap = true;
    if (onOff(el(tcPr, "w:tcFitText"))) cell.fitText = true;
    if (onOff(el(tcPr, "w:hideMark"))) cell.hideMark = true;
  }
  return cell;
}

// ---------------------------------------------------------------------------
// Content controls (w:sdt)

/** w:sdtPr → IRSdtProps. Returns null when there are no properties at all
 *  (some producers emit bare w:sdt wrappers — those just unwrap). */
function parseSdtPr(pr: XmlNode | undefined): IRSdtProps | null {
  if (!pr) return null;
  const props: IRSdtProps = { type: "richText" };
  const alias = el(pr, "w:alias");
  const aliasVal = alias && attr(alias, "w:val");
  if (aliasVal) props.alias = aliasVal;
  const tag = el(pr, "w:tag");
  const tagVal = tag && attr(tag, "w:val");
  if (tagVal) props.tag = tagVal;
  if (el(pr, "w:text")) props.type = "plainText";
  const list = el(pr, "w:dropDownList") ?? el(pr, "w:comboBox");
  if (list) {
    props.type = list.tagName === "w:dropDownList" ? "dropDown" : "comboBox";
    props.listItems = els(list, "w:listItem").map((li) => ({
      display: attr(li, "w:displayText") ?? attr(li, "w:value") ?? "",
      value: attr(li, "w:value") ?? attr(li, "w:displayText") ?? "",
    }));
  }
  const date = el(pr, "w:date");
  if (date) {
    props.type = "date";
    const fmt = el(date, "w:dateFormat");
    const fmtVal = fmt && attr(fmt, "w:val");
    if (fmtVal) props.dateFormat = fmtVal;
  }
  const checkbox = el(pr, "w14:checkbox");
  if (checkbox) {
    props.type = "checkbox";
    const checked = el(checkbox, "w14:checked");
    const v = checked && attr(checked, "w14:val");
    props.checked = v === "1" || v === "true";
    const stateSym = (name: string): { font: string; val: string } | undefined => {
      const s = el(checkbox, name);
      const font = s && attr(s, "w14:font");
      const val = s && attr(s, "w14:val");
      return font && val ? { font, val: val.toUpperCase() } : undefined;
    };
    const checkedSym = stateSym("w14:checkedState");
    if (checkedSym) props.checkedSymbol = checkedSym;
    const uncheckedSym = stateSym("w14:uncheckedState");
    if (uncheckedSym) props.uncheckedSymbol = uncheckedSym;
  }
  if (el(pr, "w:showingPlcHdr")) props.placeholder = true;
  if (onOff(el(pr, "w:temporary"))) props.temporary = true;
  const lock = el(pr, "w:lock");
  const lockVal = lock && attr(lock, "w:val");
  if (lockVal === "contentLocked" || lockVal === "sdtContentLocked") props.lockContent = true;
  if (lockVal === "sdtLocked" || lockVal === "sdtContentLocked") props.lockControl = true;
  const carried = carry(pr, CARRY.sdtPr);
  if (carried) props.carried = carried;
  return props;
}

// ---------------------------------------------------------------------------
// Section properties

function parseSection(sectPr: XmlNode, warnings: WarningSink): IRSection {
  const section: IRSection = {};
  const carried = carrySection(sectPr);
  if (carried) section.carried = carried;
  const pgSz = el(sectPr, "w:pgSz");
  const w = numAttr(pgSz, "w:w");
  if (w !== undefined) section.pageWidthTwips = w;
  const h = numAttr(pgSz, "w:h");
  if (h !== undefined) section.pageHeightTwips = h;
  const pgMar = el(sectPr, "w:pgMar");
  if (pgMar) {
    const top = numAttr(pgMar, "w:top");
    const right = numAttr(pgMar, "w:right");
    const bottom = numAttr(pgMar, "w:bottom");
    const left = numAttr(pgMar, "w:left");
    if (top !== undefined && right !== undefined && bottom !== undefined && left !== undefined) {
      section.marginTwips = { top, right, bottom, left };
    }
    const headerDist = numAttr(pgMar, "w:header");
    if (headerDist !== undefined) section.headerDistTwips = headerDist;
    const footerDist = numAttr(pgMar, "w:footer");
    if (footerDist !== undefined) section.footerDistTwips = footerDist;
  }
  const headerRefs = bandRefs(els(sectPr, "w:headerReference"));
  if (headerRefs) section.headerRefs = headerRefs;
  const footerRefs = bandRefs(els(sectPr, "w:footerReference"));
  if (footerRefs) section.footerRefs = footerRefs;
  if (el(sectPr, "w:titlePg")) section.titlePg = true;

  const cols = el(sectPr, "w:cols");
  if (cols) {
    const colEls = els(cols, "w:col");
    // count: explicit @w:num, else inferred from the w:col children.
    const count = numAttr(cols, "w:num") ?? (colEls.length > 1 ? colEls.length : 1);
    if (count > 1) {
      section.columns = { count };
      const space = numAttr(cols, "w:space");
      if (space !== undefined) section.columns.spaceTwips = space;
      if (attr(cols, "w:sep") === "1" || attr(cols, "w:sep") === "true") section.columns.sep = true;
      // Unequal columns: w:equalWidth="0" + a w:col per column.
      if (colEls.length === count) {
        const list = colEls.map((cel) => ({
          wTwips: numAttr(cel, "w:w") ?? 0,
          spaceTwips: numAttr(cel, "w:space") ?? 0,
        }));
        if (list.some((c) => c.wTwips > 0)) section.columns.cols = list;
      }
    }
  }
  const pgBorders = el(sectPr, "w:pgBorders");
  if (pgBorders) {
    const offsetFrom = attr(pgBorders, "w:offsetFrom");
    const borders: import("./types").IRPageBorders = {
      offsetFrom: offsetFrom === "text" ? "text" : "page",
    };
    const edge = (name: "top" | "right" | "bottom" | "left"): void => {
      const e = el(pgBorders, "w:" + name);
      if (!e) return;
      const sz = numAttr(e, "w:sz");
      const space = numAttr(e, "w:space");
      const color = attr(e, "w:color");
      borders[name] = {
        style: attr(e, "w:val") ?? "single",
        ...(sz !== undefined ? { sz } : {}),
        ...(space !== undefined ? { space } : {}),
        ...(color !== undefined ? { color } : {}),
      };
    };
    edge("top");
    edge("right");
    edge("bottom");
    edge("left");
    if (borders.top || borders.right || borders.bottom || borders.left) section.pageBorders = borders;
  }
  const pgNumStart = pageNumberStart(sectPr);
  if (pgNumStart !== undefined) section.pageNumberStart = pgNumStart;
  const pgNumFormat = pageNumberFormat(sectPr);
  if (pgNumFormat) section.pageNumberFormat = pgNumFormat;
  const lnNum = decodeLineNumbering(el(sectPr, "w:lnNumType"));
  if (lnNum) section.lineNumbering = lnNum;
  const bodyType = val(sectPr, "w:type");
  if (bodyType === "evenPage" || bodyType === "oddPage" || bodyType === "continuous") section.breakType = bodyType;
  return section;
}

// ---------------------------------------------------------------------------
// Footnotes (footnotes.xml)

/** footnotes.xml → IR block stories keyed by footnote id. The standard
 *  separator/continuation pseudo-notes (negative ids / type attrs) are skipped;
 *  only real notes are returned. Each note's leading w:footnoteRef placeholder
 *  is dropped (parseRun ignores it) — the engine paints the number. */
export function parseFootnotesXml(
  xmlText: string,
  partName: string,
  warnings: WarningSink,
  sdts: Record<string, IRSdtProps> = {},
  fields: Record<string, FieldDef> = {},
): Map<string, IRBlock[]> {
  const out = new Map<string, IRBlock[]>();
  const root = rootEl(parseXml(xmlText, partName), "w:footnotes");
  if (!root) return out;
  const ctx: ParseCtx = {
    warnings,
    namespaces: namespacesOf(root),
    fieldTokens: false,
    sdts,
    nextSdt: { n: Object.keys(sdts).length },
    blockSdtStack: [],
    inlineSdtStack: [],
    pendingBookmarks: [],
    currentBookmarks: null,
    pendingMarkers: [],
    currentMarkers: null,
    trackFields: false,
    fieldTrack: newFieldTrack(fields),
  };
  for (const note of els(root, "w:footnote")) {
    const fnId = attr(note, "w:id");
    if (fnId === undefined) continue;
    const type = attr(note, "w:type"); // "separator" | "continuationSeparator" | …
    if (type) continue; // pseudo-notes, not real footnotes
    ctx.awaitsNumber = true;
    out.set(fnId, walkStory(children(note), ctx));
  }
  return out;
}

// ---------------------------------------------------------------------------
// Endnotes (endnotes.xml) — mirror of parseFootnotesXml. Endnotes lay out at
// the END of the document rather than each page bottom; the IR is identical.

/** endnotes.xml → IR block stories keyed by endnote id. The standard
 *  separator/continuation pseudo-notes (type attrs) are skipped; only real
 *  notes are returned. Each note's leading w:endnoteRef placeholder is dropped
 *  (parseRun ignores it) — the engine paints the number. */
export function parseEndnotesXml(
  xmlText: string,
  partName: string,
  warnings: WarningSink,
  sdts: Record<string, IRSdtProps> = {},
  fields: Record<string, FieldDef> = {},
): Map<string, IRBlock[]> {
  const out = new Map<string, IRBlock[]>();
  const root = rootEl(parseXml(xmlText, partName), "w:endnotes");
  if (!root) return out;
  const ctx: ParseCtx = {
    warnings,
    namespaces: namespacesOf(root),
    fieldTokens: false,
    sdts,
    nextSdt: { n: Object.keys(sdts).length },
    blockSdtStack: [],
    inlineSdtStack: [],
    pendingBookmarks: [],
    currentBookmarks: null,
    pendingMarkers: [],
    currentMarkers: null,
    trackFields: false,
    fieldTrack: newFieldTrack(fields),
  };
  for (const note of els(root, "w:endnote")) {
    const enId = attr(note, "w:id");
    if (enId === undefined) continue;
    const type = attr(note, "w:type"); // "separator" | "continuationSeparator" | …
    if (type) continue; // pseudo-notes, not real endnotes
    ctx.awaitsNumber = true;
    out.set(enId, walkStory(children(note), ctx));
  }
  return out;
}
