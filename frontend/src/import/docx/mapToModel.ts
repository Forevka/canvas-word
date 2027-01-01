// IR → canvas-word model. This is the lossy stage: everything the model
// can't hold is decided HERE (with a warning), never silently in the parser.
//
// Policies (see IMPORT.md "Lossy mappings"):
//   w:br soft break  → paragraph split (split halves hug: zero space between)
//   w:tab            → fixed spaces
//   gridSpan/vMerge  → padded uniform cell grid
//   inline images    → block-level ImageBlock (paragraph splits around it)
//   images in cells  → ImageBlock inside the cell's block list (incl. anchored/floating)

import { type MathRow, BIBLIOGRAPHY_BLOCK, CARRIED_OBJECT, type CarriedObject, CUT_AS_IN_WORD } from "@cw/shared";
import type {
  Block,
  BookmarkRange,
  CharStyle,
  ColumnEntry,
  DocPosition,
  EmphasisMark,
  EquationBlock,
  ImageBlock,
  PageBorderEdge,
  PageBorders,
  ParaStyle,
  LineNumbering,
  ObjectSpacing,
  Paragraph,
  Run,
  SdtProps,
  RowProps,
  SectionPatch,
  SectionProps,
  ShapeBlock,
  ShapeDash,
  ShapePath,
  ShapePreset,
  ShapeStroke, ShapeTextBody,
  TabAlign,
  TableBlock,
  TableCell,
  TableRow,
  TabLeader,
  TabStop,
  UnderlineStyle,
} from "@cw/shared";
import { hasRtlChars } from "../../layout/bidi";
import type { Carried, NamedStyle, Stylesheet } from "@cw/shared";
import type { ListDefinition, ListLevel, ListNumberFormat } from "@cw/shared";
import type { TableCond, TableCondProps, TableStyle } from "@cw/shared";
import { namesEastAsianFont } from "../../fonts/naturalHeights";
import { AUTO_PARA_SPACING_PX, defaultStylesheet, HIGHLIGHT_HEX, holdsEmptySdt, isHiddenParagraph, normalizeRuns, objectSpacing, PLAIN_LINK, textOfRuns, fontNames } from "@cw/shared";
import { cellBordersFromIR, mergeBorders, paraBordersFromIR, resolveCellBorders, runBorderFromIR, tableBordersFromIR, type BorderSources, type CellPosition } from "./borders";
import { carriedAnchor, toItsSide } from "./anchor";
import { HOLDS, indentXml, listPlace, LOOSE, NOT_DEFAULT, PIECE, SYMBOL_BULLETS, LINES_READ } from "./carry";
import type { MediaStore } from "./media";
import type { NumberingData } from "./numbering";
import { carriedGrid, columnsOfCells } from "./tableWidth";
import type { ResolvedTableStyle, StyleResolver, StylesData, TableLayer, TableLayers } from "./styles";
import type {
  IRBibliography,
  IRBlock,
  IRBorders,
  IRInline,
  IRLineNumbering,
  IRListDefinition,
  IRPageBorders,
  IRParaProps,
  IRParagraph,
  IRShapeGroup,
  IRRunProps,
  IRSdtProps,
  IRSection,
  IRTable,
  IRTableCell,
} from "./types";
import { EMBEDDED_SKIPPED, WarningSink } from "./types";
import { EQUATION_DISPLAY_PX } from "../../layout/math/equationLayout";
import { emuToPx, halfPointsToPx, marginTwipsToPx, round2, round4, twipsToPx } from "./units";
import { readRooms, rowPlace, type RowRoom } from "./verticalRoom";

/** Word's w:header and w:footer when a section has none. */
const DEFAULT_BAND_DISTANCE_PX = 48;

const PAGE_BORDER_STYLES = new Set(["single", "double", "dashed", "dotted", "thick", "none"]);

/** IR newspaper columns → model columns (twips→px, per-column widths + sep). */
function irColumnsToModel(
  c: NonNullable<IRSection["columns"]>,
): { count: number; gapPx: number; sep?: boolean; cols?: ColumnEntry[] } {
  // OOXML default column gap is 720 twips (0.5") when w:space is absent.
  const out = { count: c.count, gapPx: round2(twipsToPx(c.spaceTwips ?? 720)) } as {
    count: number;
    gapPx: number;
    sep?: boolean;
    cols?: ColumnEntry[];
  };
  if (c.sep) out.sep = true;
  if (c.cols && c.cols.length === c.count) {
    out.cols = c.cols.map((col) => ({
      widthPx: round2(twipsToPx(col.wTwips)),
      spaceAfterPx: round2(twipsToPx(col.spaceTwips)),
    }));
  }
  return out;
}

/** IR page borders → model PageBorders (eighth-points→px, points→px, color). */
function irPageBordersToModel(b: IRPageBorders): PageBorders {
  const edge = (e: IRPageBorders["top"]): PageBorderEdge | undefined => {
    if (!e) return undefined;
    const style = (PAGE_BORDER_STYLES.has(e.style) ? e.style : "single") as PageBorderEdge["style"];
    return {
      style,
      widthPx: e.sz !== undefined ? round2(e.sz / 6) : 1, // w:sz is eighth-points
      color: !e.color || e.color === "auto" ? "#000000" : `#${e.color}`,
      spacePx: round2(((e.space ?? 0) * 96) / 72), // w:space is points
    };
  };
  const out: PageBorders = { offsetFrom: b.offsetFrom ?? "page" };
  const top = edge(b.top);
  if (top) out.top = top;
  const right = edge(b.right);
  if (right) out.right = right;
  const bottom = edge(b.bottom);
  if (bottom) out.bottom = bottom;
  const left = edge(b.left);
  if (left) out.left = left;
  return out;
}

/** IR line numbering → model LineNumbering (distance twips→px; counts as-is). */
function irLineNumberingToModel(ln: IRLineNumbering): LineNumbering {
  const out: LineNumbering = {};
  if (ln.countBy !== undefined) out.countBy = ln.countBy;
  if (ln.start !== undefined) out.start = ln.start;
  if (ln.restart !== undefined) out.restart = ln.restart;
  if (ln.distanceTwips !== undefined) out.distancePx = round2(twipsToPx(ln.distanceTwips));
  return out;
}

/** Resolves a hyperlink relationship id to a URL (the part's external rels). */
export type LinkResolver = (relId: string) => string | undefined;
const NO_LINKS: LinkResolver = () => undefined;

// Fallbacks for properties NOTHING specifies (no docDefaults, no style, no
// direct formatting). These mirror what Word itself renders for a bare
// document — single line spacing, no space after, Times New Roman 12pt —
// NOT the editor's native defaults: an imported page must look like it did
// in Word, even where the file is silent.
const DEFAULT_CHAR: CharStyle = {
  fontFamily: "Times New Roman, serif",
  fontSizePx: 16, // 12pt
  bold: false,
  italic: false,
  underline: false,
  strikethrough: false,
  color: "#000000",
};

const DEFAULT_PARA: ParaStyle = {
  align: "left",
  lineHeight: 1,
  spaceBeforePx: 0,
  spaceAfterPx: 0,
  indentFirstLinePx: 0,
  indentLeftPx: 0,
};

/** US Letter at 96dpi, 1in margins — matches sampleDoc. */
const DEFAULT_SECTION: SectionProps = {
  pageWidthPx: 816,
  pageHeightPx: 1056,
  marginPx: { top: 96, right: 96, bottom: 96, left: 96 },
};

export interface Mapper {
  /** Map a block list (document body, header story, footer story). resolveLink
   *  resolves that part's hyperlink rels (body and bands have separate rels). */
  /** `body`: these are the blocks of the document itself, which has pages to begin. */
  mapBlocks(blocks: IRBlock[], media: MediaStore, resolveLink?: LinkResolver, body?: boolean): Block[];
  mapSection(section: IRSection | null): SectionProps;
  /** The editor assumes at least one block (the caret needs a home). */
  emptyParagraph(): Paragraph;
  /** Model list definitions for the lists actually referenced — for Document.lists. */
  lists(): Record<string, ListDefinition>;
  /** Bookmark name → resolved model range, collected across all mapped stories. */
  bookmarks(): Record<string, BookmarkRange>;
  /** Footnotes referenced (in document order) — the pipeline maps their bodies
   *  into Document.footnotes. `noteId` is the model key, `docxId` the source id. */
  footnoteRefs(): { docxId: string; noteId: string }[];
  /** Endnotes referenced (in document order) — the pipeline maps their bodies
   *  into Document.endnotes. `noteId` is the model key, `docxId` the source id. */
  endnoteRefs(): { docxId: string; noteId: string }[];
  /** The sections before the last one that were kept, for their headers and footers. */
  keptSections(): { props: IRParaProps; patch: SectionPatch }[];
  /** The `TOC` fields in order: verbatim instruction, and the blocks of their results. */
  tocFields(): { instruction: string; blockIds: string[] }[];
  /** The ids of tables without a width, which are as wide as their columns. */
  asWideAsColumns: ReadonlySet<string>;
}

/** Cell/table/table-style shading cascade pick (issue #150): return the first
 *  layer that DEFINES shading — a fill string OR an explicit clear (`null`) — so a
 *  clear at a more-specific layer suppresses a fill inherited from a less-specific
 *  one. `undefined` means "this layer didn't touch shading" and is skipped. */
function firstDefinedShd(...layers: (string | null | undefined)[]): string | null | undefined {
  for (const l of layers) if (l !== undefined) return l;
  return undefined;
}

export function createMapper(
  warnings: WarningSink,
  styles: StyleResolver,
  tableLayers: TableLayers,
  sdts: Record<string, IRSdtProps> = {},
  numbering: NumberingData = new Map(),
  tableStyle: (styleId: string) => ResolvedTableStyle = () => ({}),
  /** The last section, and the paragraphs that end the others. */
  lastSection: IRSection | null = null,
  endsOfSections: readonly IRParaProps[] = [],
  tableIndent: (styleId: string | undefined) => number | undefined = () => undefined,
  /** Before Word 2013 a table's indent is where its text begins, and not its edge. */
  indentOfText = false,
): Mapper {
  // Import-distinct id prefix: commands.ts mints `n…`, sampleDoc `b…`.
  let nextId = 0;
  const id = (): string => `i${nextId++}`;

  // In a cell the style of its table counts too.
  let inCell: TableLayer | undefined;
  const resolver: StyleResolver = { ...styles, run: (p, direct) => styles.run(p, direct, inCell), para: (direct) => styles.para(direct, inCell) };

  // Bookmarks with their place in the model. The end may be in a later block than the start, and
  // is found by the w:id. In each part these are its own (`media` is that of the part), and where
  // two have the same one, an end is that of the last one before it that is open.
  const asWideAsColumns = new Set<string>();
  const bookmarks: { name: string; start: DocPosition; end?: DocPosition }[] = [];
  const openBookmarks = new Map<MediaStore, Map<string, typeof bookmarks>>();

  // Footnote markers numbered sequentially in document order (docx id → number),
  // matching the editor's renumber convention. The pipeline maps the referenced
  // bodies into Document.footnotes keyed by `fn<docxId>`.
  const footnoteNum = new Map<string, string>();
  const footnoteOrder: string[] = [];
  const footnoteNumber = (docxId: string, own?: boolean): string => {
    if (own) {
      if (!footnoteOrder.includes(docxId)) footnoteOrder.push(docxId);
      return "";
    }
    let num = footnoteNum.get(docxId);
    if (num === undefined) {
      num = String(footnoteNum.size + 1);
      footnoteNum.set(docxId, num);
      footnoteOrder.push(docxId);
    }
    return num;
  };

  // Endnote markers numbered sequentially in document order (docx id → number),
  // mirroring footnotes. The pipeline maps the referenced bodies into
  // Document.endnotes keyed by `en<docxId>`.
  const endnoteNum = new Map<string, string>();
  const endnoteOrder: string[] = [];
  const endnoteNumber = (docxId: string, own?: boolean): string => {
    if (own) {
      if (!endnoteOrder.includes(docxId)) endnoteOrder.push(docxId);
      return "";
    }
    let num = endnoteNum.get(docxId);
    if (num === undefined) {
      num = String(endnoteNum.size + 1);
      endnoteNum.set(docxId, num);
      endnoteOrder.push(docxId);
    }
    return num;
  };

  // Model list definitions, built lazily as numIds are referenced during the body
  // walk; the lists() getter then realizes any remaining DEFINED-but-unused ones
  // so authored list styles survive a round-trip before being applied.
  const usedLists = new Map<string, ListDefinition>();
  const listDefFor = (numId: string): ListDefinition | undefined => {
    const cached = usedLists.get(numId);
    if (cached) return cached;
    const ir = numbering.get(numId);
    if (!ir) return undefined;
    const def = buildListDefinition(ir);
    usedLists.set(numId, def);
    return def;
  };

  // What a run with no formatting at all resolves to in THIS document
  // (docDefaults + default paragraph style) — empty paragraphs and padded
  // table cells must carry the document's defaults, not the editor's.
  const documentChar = mapCharStyle(resolver.run(undefined, {}));
  const documentPara = mapParaStyle(resolver.para({}));

  const bibliography = ({ all, locked }: IRBibliography): Block => ({ kind: "custom", id: id(), revision: 0, customType: BIBLIOGRAPHY_BLOCK, data: { ...(all ? { all } : {}), ...(locked ? { locked } : {}) } });
  const emptyParagraph = (): Paragraph => ({
    kind: "paragraph",
    id: id(),
    revision: 0,
    runs: [{ text: "", style: { ...documentChar } }],
    style: { ...documentPara },
  });

  /** Apply list membership to a resolved paragraph style. The engine ADDS the
   *  list level's indent to the paragraph's own (engine.ts ~L446), so subtract
   *  the level indent here to avoid double-counting; the marker hang is handled
   *  by the level's hangingPx, so zero the paragraph's first-line indent. An indent
   *  that can't be said so is kept as it was read (see `listPlace`).
   *  Returns the level indent (px) so soft-break continuation lines — which
   *  drop list membership — can restore it and stay aligned under the item. */
  const applyListMembership = (style: ParaStyle, { list: ref, indentLeftTwips: left, indentFirstLineTwips: first }: IRParaProps): number => {
    // Tri-state (issue #152): null = explicit numId=0 removal (opt out of an
    // inherited style list) — record the marker so export re-emits it; undefined =
    // simply not in a list (inherit).
    if (ref === null) {
      style.listCleared = true;
      return 0;
    }
    if (!ref) return 0;
    const def = listDefFor(ref.numId);
    if (!def) {
      warnings.add("list-missing", "A list reference had no matching definition — markers were dropped.");
      return 0;
    }
    style.list = { listId: ref.numId, level: ref.level };
    const lvl = def.levels[Math.min(ref.level, def.levels.length - 1)];
    const levelIndentPx = lvl ? lvl.indentLeftPx : 0;
    const added = left === undefined ? 0 : round2(style.indentLeftPx - levelIndentPx);
    if (added < 0 || (first !== undefined && style.indentFirstLinePx !== -(lvl?.hangingPx ?? 0))) {
      const px = { indentLeftPx: left === undefined ? levelIndentPx : style.indentLeftPx, indentRightPx: style.indentRightPx ?? 0, indentFirstLinePx: first === undefined ? -(lvl?.hangingPx ?? 0) : style.indentFirstLinePx };
      style.carried = { ...style.carried, "w:ind": indentXml(px), "w:numPr": listPlace(style.list) };
    }
    style.indentLeftPx = Math.max(0, added);
    style.indentFirstLinePx = 0;
    return levelIndentPx;
  };

  /** The section that ends at a paragraph, read like the last one. */
  const sectionOf = (p: IRParaProps): SectionProps =>
    mapSection({
      ...(p.sectionPgSize ? { pageWidthTwips: p.sectionPgSize.w, pageHeightTwips: p.sectionPgSize.h } : {}),
      ...(p.sectionMarginTwips ? { marginTwips: p.sectionMarginTwips } : {}),
      ...(p.sectionHeaderDistTwips !== undefined ? { headerDistTwips: p.sectionHeaderDistTwips } : {}),
      ...(p.sectionFooterDistTwips !== undefined ? { footerDistTwips: p.sectionFooterDistTwips } : {}),
      ...(p.sectionColumns ? { columns: p.sectionColumns } : {}),
      ...(p.sectionPageNumberStart !== undefined ? { pageNumberStart: p.sectionPageNumberStart } : {}),
      ...(p.sectionPageNumberFormat ? { pageNumberFormat: p.sectionPageNumberFormat } : {}),
      ...(p.sectionPgBorders ? { pageBorders: p.sectionPgBorders } : {}),
      ...(p.sectionLineNumbering ? { lineNumbering: p.sectionLineNumbering } : {}),
      ...(p.sectionCarried ? { carried: p.sectionCarried } : {}),
      ...(p.sectionBreak === "continuous" ? { breakType: p.sectionBreak } : p.sectionBreakType ? { breakType: p.sectionBreakType } : {}),
    });
  const last = mapSection(lastSection);
  const sections = [...endsOfSections.map(sectionOf), last];
  const indexOf = new Map(endsOfSections.map((p, i) => [p, i]));

  /** A section other than the last. What it leaves out would be that of the last one here, and
   *  isn't in Word. */
  const patchOf = ({ breakType: _, ...own }: SectionProps): SectionPatch => ({
    ...own,
    ...(last.columns && !own.columns ? { columns: null } : {}),
    ...(last.pageBorders && !own.pageBorders ? { pageBorders: { offsetFrom: "page" } } : {}),
    ...(last.headerDistancePx !== undefined && own.headerDistancePx === undefined ? { headerDistancePx: DEFAULT_BAND_DISTANCE_PX } : {}),
    ...(last.footerDistancePx !== undefined && own.footerDistancePx === undefined ? { footerDistancePx: DEFAULT_BAND_DISTANCE_PX } : {}),
  });

  const lastParagraphOf = (mapped: Block[]): Paragraph | undefined => {
    for (let i = mapped.length - 1; i >= 0; i--) if (mapped[i]!.kind === "paragraph") return mapped[i] as Paragraph;
    return undefined;
  };

  const keptSections: { props: IRParaProps; patch: SectionPatch }[] = [];

  // The first TOC field's anchor (block id + instruction), captured as blocks are
  // mapped (a paragraph may split into several blocks, so an ordinal can't find it).
  const tocBlocks = new Map<{ instruction: string }, string[]>();

  const mapBlocks = (blocks: IRBlock[], media: MediaStore, resolveLink: LinkResolver = NO_LINKS, body = false): Block[] => {
    const out: Block[] = [];
    let section = 0;
    for (const irBlock of blocks) {
      const start: Paragraph[] = [];
      const mapped: Block[] =
        irBlock.kind === "paragraph"
          ? mapParagraph(irBlock, media, resolveLink, body ? start : undefined)
            : irBlock.kind === "bibliography"
            ? [bibliography(irBlock)]
            : [mapTable(irBlock, media, resolveLink)];

      // Custom-field membership of what doesn't say so itself. What does: see markRegions.
      if (irBlock.fieldId) for (const b of mapped) b.fieldId = irBlock.fieldId;
      if (body) for (const b of mapped) toItsSide(b, sections[section]!);

      // Block-level content-control ancestry: stamp every produced model block.
      if (irBlock.sdtPath) for (const b of mapped) b.sdtPath = irBlock.sdtPath;

      // TOC field anchor: record the real model blocks (paragraphs first) so a headless
      // render places the built TOC exactly here.
      if (irBlock.kind === "paragraph" && irBlock.tocField && mapped.length > 0) {
        const paras = mapped.filter((b) => b.kind === "paragraph");
        const ids = tocBlocks.get(irBlock.tocField) ?? [];
        for (const b of paras.length > 0 ? paras : mapped) ids.push(b.id);
        tocBlocks.set(irBlock.tocField, ids);
      }

      const index = irBlock.kind === "paragraph" ? indexOf.get(irBlock.props) : undefined;
      if (irBlock.kind === "paragraph" && index !== undefined) {
        section = index + 1;
        // OOXML: the w:sectPr of a paragraph, the type of the break included, describes the
        // section that ends there. So does sectionBreak (engine pages at the next block).
        let carrier = lastParagraphOf(mapped);
        // An empty paragraph in front of a continuous section takes no room in Word, but
        // does here.
        const before = out[out.length - 1];
        if (sections[index + 1]!.breakType === "continuous" && before?.kind === "paragraph" && !before.style.sectionBreak && mapped.length === 1 && carrier === mapped[0] && holdsNothing(irBlock)) {
          carrier = before;
          if (textOfRuns(before.runs) === "") before.style.carried = { ...before.style.carried, [HOLDS]: "folded" };
          mapped.length = 0;
        }
        if (!carrier) {
          carrier = emptyParagraph();
          if (mapped.length > 0) carrier.style.carried = { [HOLDS]: "before" };
          mapped.push(carrier);
        }
        const patch = patchOf(sections[index]!);
        carrier.style.sectionBreak = { type: sections[index]!.breakType ?? "nextPage", props: patch };
        keptSections.push({ props: irBlock.props, patch });
      }
      for (const s of start) out.push({ ...s, ...(irBlock.fieldId ? { fieldId: irBlock.fieldId } : {}), ...(irBlock.sdtPath ? { sdtPath: irBlock.sdtPath } : {}) });
      for (const m of mapped) out.push(m);
    }
    keepHeadingWithFollowingFigure(out);
    out.forEach((b, i) => {
      if (b.kind === "paragraph" && i > 0 && out[i - 1]!.kind !== "paragraph" && resolver.isCaption(b.style.namedStyle)) b.style.carried = { ...b.style.carried, [LOOSE]: b.style.carried?.[LOOSE] ? "before next" : "before" };
    });
    return out;
  };

  /** An empty paragraph that is there only for its w:sectPr. */
  const holdsNothing = (p: IRBlock): boolean =>
    p.kind === "paragraph" && p.inlines.length === 0 && !p.bookmarks?.length && !p.fieldId && !p.sdtPath && p.tocField === undefined && !p.props.pageBreakBefore && !p.props.list;

  /** Don't strand a section heading above its figure: when a heading is followed
   *  — through only blank lines and a short caption — by an image or table, mark
   *  the heading (and that caption) "keep with next" so the engine's keep-chain
   *  rides them to the figure's page. These reports leave the heading's keepNext
   *  off, so a Heading1 like FLOOD MAP otherwise sits at a page bottom while its
   *  map flows to the next page. Bounded to a tight group so a heading above real
   *  body text (with a figure further down) is NOT pulled. */
  const keepHeadingWithFollowingFigure = (blocks: Block[]): void => {
    const isFigure = (b: Block): boolean => b.kind === "image" || b.kind === "table";
    const isBlank = (b: Block): boolean =>
      b.kind === "paragraph" && b.runs.every((r) => r.text.trim().length === 0 || r.style.hidden);
    const textLen = (b: Block): number => (b.kind === "paragraph" ? b.runs.reduce((s, r) => s + r.text.length, 0) : 0);
    for (let i = 0; i < blocks.length; i++) {
      const h = blocks[i]!;
      if (h.kind !== "paragraph" || !h.style.namedStyle || !resolver.isHeading(h.style.namedStyle)) continue;
      const between: Paragraph[] = [];
      let captions = 0;
      let figureAt = -1;
      for (let j = i + 1; j < blocks.length && j <= i + 6; j++) {
        const b = blocks[j]!;
        if (isFigure(b)) {
          figureAt = j;
          break;
        }
        if (b.kind !== "paragraph") break; // anything else ends the tight group
        if (isBlank(b)) continue; // blank spacer — the engine bridges it
        if (captions >= 2 || textLen(b) > 300) break; // real body content, not a caption
        captions++;
        between.push(b);
      }
      if (figureAt < 0) continue;
      for (const p of [h, ...between]) {
        if (p.style.keepWithNext) continue;
        p.style.keepWithNext = true;
        p.style.carried = { ...p.style.carried, [LOOSE]: "next" };
      }
    }
  };

  // -------------------------------------------------------------------------
  // Paragraphs

  /** One IR paragraph maps to 1..N model blocks: page and column breaks split it, and
   *  inline images surface as block-level ImageBlocks between the text fragments. In the body,
   *  one that begins with a block and is to begin a new page has a paragraph for that in
   *  front of it, which goes to `start`. */
  function mapParagraph(ir: IRParagraph, media: MediaStore, resolveLink: LinkResolver, start?: Paragraph[]): Block[] {
    const effPara = resolver.para(ir.props);
    const style = mapParaStyle(effPara);
    if (ir.carried) style.carried = ir.carried;
    const listLevelIndentPx = applyListMembership(style, effPara);
    // Empty paragraphs take the paragraph MARK's formatting (w:pPr/w:rPr over
    // the style cascade) — that's what sizes the empty line in Word.
    const markChar = mapCharStyle(resolver.run(ir.props.styleId, ir.props.markRunProps ?? {}));
    const blocks: Block[] = [];
    /** Those of them that have a line of their own, with its font and what is drawn beyond them. */
    const objects = new Map<Block, { line?: CharStyle; effect?: Pick<ObjectSpacing, "effectAbovePx" | "effectBelowPx"> }>();
    let runs: Run[] = [];
    let trailingBreak = false;
    // Whether there is something on the line that we are in. A block of its own ends that
    // line, so a line break beside one isn't another line.
    let lineOpen = false;
    // A line break beside a block of its own isn't in the text: what comes behind it says so.
    let broken = false;
    const behindBreak = new Set<Block>();
    const floating = new Set<Block>();
    // Set by a page/column break; consumed by the NEXT emitted paragraph — what
    // follows the break starts a new page (or newspaper column).
    let pendingPageBreak = false;
    let pendingColumnBreak = false;
    // Only its first part begins the new page that the paragraph itself is to begin.
    let begun = false;

    const paraOf = (paraRuns: Run[]): Paragraph => {
      const paraStyle = { ...style };
      if (begun) delete paraStyle.pageBreakBefore;
      begun = true;
      if (pendingPageBreak) {
        paraStyle.pageBreakBefore = true;
        if (paraRuns.length === 0 && markBeforeBreak) paraStyle.pageBreakOnly = blocks.length > 0 ? "end" : "line";
        pendingPageBreak = false;
      }
      if (pendingColumnBreak) {
        paraStyle.columnBreakBefore = true;
        pendingColumnBreak = false;
      }
      const para: Paragraph = {
        kind: "paragraph",
        id: id(),
        revision: 0,
        runs: normalizeRuns(paraRuns, markChar),
        style: paraStyle,
      };
      if (isHiddenParagraph(para) && markChar.hidden !== true) paraStyle.markShown = true;
      if (broken) behindBreak.add(para);
      broken = false;
      return para;
    };
    const flushPara = (): void => {
      if (runs.length === 0) return;
      blocks.push(paraOf(runs));
      runs = [];
    };
    /** `ownLine`: false for what floats, and takes no line. */
    const pushBlock = (block: Block, inline: IRInline, ownLine: boolean): void => {
      if (start && !begun && !pendingPageBreak && !pendingColumnBreak && (!ownLine || runs.length === 0)) {
        if (style.pageBreakBefore) start.push({ ...emptyParagraph(), style: { ...documentPara, pageBreakBefore: true, pageBreakOnly: "start" } });
        begun = true;
      }
      // It stands beside the text, whose lines go on: in front of them all here.
      if (!ownLine && runs.length > 0) {
        const textAt = blocks.length;
        if (pendingPageBreak || pendingColumnBreak) blocks.push(paraOf([]));
        for (const c of cuts) if (c.block === textAt) c.block = blocks.length + 1;
        const own = { ...block, ...inResult(inline) };
        blocks.push(own);
        floating.add(own);
        return;
      }
      const last = runs.at(-1);
      const ended = last?.text.endsWith("\v") === true;
      if (ended) runs[runs.length - 1] = { ...last!, text: last!.text.slice(0, -1) };
      flushPara();
      if (ended) broken = true;
      // It can't carry a page/column break — give the break a carrier.
      if (pendingPageBreak || pendingColumnBreak) {
        blocks.push(paraOf([]));
        trailingBreak = false;
      }
      const own = { ...block, ...inResult(inline) };
      blocks.push(own);
      if (!ownLine) return void floating.add(own);
      if (broken) behindBreak.add(own);
      broken = false;
      // Word before 2013 takes the paragraph mark's, not that of the object's run.
      const line = block.kind === "equation" ? undefined : runSetsLine && "props" in inline && inline.props ? mapCharStyle(resolver.run(ir.props.styleId, inline.props)) : markChar;
      const effect = "effectEmu" in inline ? inline.effectEmu : undefined;
      objects.set(own, { ...(line ? { line } : {}), ...(effect ? { effect: { effectAbovePx: round2(emuToPx(effect.above)), effectBelowPx: round2(emuToPx(effect.below)) } } : {}) });
      trailingBreak = false;
      lineOpen = true;
    };

    // Where each inline begins in the model: how many blocks are done, and how much text
    // the one after them has. Bookmark markers are found by it (below).
    const cuts: { block: number; offset: number }[] = [];
    const cut = (): void => void (ir.bookmarkMarkers && cuts.push({ block: blocks.length, offset: lengthSoFar() }));
    // Runs are only added until the paragraph is done, so what was counted needn't be again.
    let counted = { runs, count: 0, length: 0 };
    const lengthSoFar = (): number => {
      if (counted.runs !== runs) counted = { runs, count: 0, length: 0 };
      for (; counted.count < runs.length; counted.count++) counted.length += runs[counted.count]!.text.length;
      return counted.length;
    };
    const inResult = (x: IRInline): { fieldId?: string } => (x.fieldId !== undefined ? { fieldId: x.fieldId } : {});
    const formula = (root: MathRow, inline: Extract<IRInline, { kind: "mathInline" | "mathPara" }>): Run => {
      // The props (linkRelId, linkAnchor) of a w:hyperlink around it go through mapRun's resolveLink.
      const run = mapRun("￼", resolver.run(ir.props.styleId, inline.props ?? {}), resolveLink, inline.sdtPath, inline.fieldId);
      run.style = { ...run.style, equation: { root, display: false } };
      return run;
    };
    for (const inline of apart(ir.inlines, style.list !== undefined)) {
      cut();
      switch (inline?.kind) {
        case "break":
          // A page/column break flushes any preceding text but emits NO empty line
          // of its own — the pending break rides the NEXT emitted paragraph. Pushing
          // a blank "before" line here strands an empty paragraph that, after a
          // full-page figure, becomes an entire blank page (the break-only paragraph
          // Word places between a full-page map and the following section).
          flushPara();
          if (inline.page) {
            if (pendingPageBreak) blocks.push(paraOf([])); // there is an empty page between two breaks
            pendingPageBreak = true;
          }
          if (inline.column) pendingColumnBreak = true;
          trailingBreak = true;
          lineOpen = false;
          break;
        case "image": {
          const image = mapImage(inline, media, style.align);
          if (image) pushBlock(image, inline, !inline.anchored);
          break;
        }
        case "object": {
          const parts = media.partsFor(inline.xml);
          if (!parts) {
            warnings.add("object-skipped", "A chart or diagram could not be kept, because a part of it is missing or too large.");
            break;
          }
          warnings.add("object-kept", "Charts and diagrams can't be shown or edited here. They stay in the document and are there again in Word.");
          const { label, xml, alt } = inline;
          const align = style.align === "center" || style.align === "right" ? style.align : "left";
          const data: CarriedObject = { label, xml, parts, align, widthPx: round2(emuToPx(inline.widthEmu)), heightPx: round2(emuToPx(inline.heightEmu)), ...(alt ? { alt } : {}) };
          pushBlock({ kind: "custom", id: id(), revision: 0, customType: CARRIED_OBJECT, data }, inline, true);
          break;
        }
        case "shape": {
          const shape = mapShape(inline, style.align, media, resolveLink);
          if (shape) pushBlock(shape, inline, !inline.anchored);
          break;
        }
        case "run": {
          const effective = resolver.run(ir.props.styleId, inline.props);
          // Hidden text (w:vanish) is PRESERVED with style.hidden (set via
          // applyRunProps) — never displayed, never caret-reachable, protected
          // from deletion — so a round-trip re-emits it instead of losing it.
          const follows = lineOpen && runs.length === 0 && inline.text.startsWith("\v");
          const text = follows ? inline.text.slice(1) : inline.text;
          if (follows) broken = true;
          trailingBreak = inline.text.endsWith("\v");
          lineOpen = !trailingBreak;
          if (text || !inline.text) runs.push(mapRun(text, effective, resolveLink, inline.sdtPath, inline.fieldId));
          break;
        }
        case "mathInline": {
          // Inline equation → a single-U+FFFC run with CharStyle.equation.
          const run = formula(inline.root, inline);
          if (inline.object) {
            const { xml, widthEmu, heightEmu, raiseHalfPoints, picture, led } = inline.object;
            const parts = media.partsFor(xml);
            if (!parts) {
              warnings.add("embedded-skipped", EMBEDDED_SKIPPED);
              const image = picture?.kind === "image" ? mapImage(picture, media, style.align) : undefined;
              if (image) pushBlock(image, inline, true);
              break;
            }
            warnings.add("embedded-kept", "Objects of other programs, such as formulas of MathType, can't be shown or edited here. They stay in the document and are there again in Word.");
            if (led) warnings.add("embedded-address-removed", "An object of another program led to an address or a file outside of this document. That was removed, so that Word doesn't go there. The object is kept.");
            let n = Object.keys(sdts).length;
            while (`object${n}` in sdts) n++;
            sdts[`object${n}`] = { type: "richText", object: { xml, parts } };
            run.style.equation!.object = {
              objectRef: `object${n}`, widthPx: round2(emuToPx(widthEmu)), heightPx: round2(emuToPx(heightEmu)), ...(raiseHalfPoints ? { raisePx: round2(halfPointsToPx(raiseHalfPoints)) } : {}),
            };
          }
          runs.push(run);
          trailingBreak = false;
          lineOpen = true;
          break;
        }
        case "mathPara": {
          const size = resolver.run(ir.props.styleId, inline.props ?? {}).sizeHalfPoints ?? 24;
          const scale = halfPointsToPx(size) / EQUATION_DISPLAY_PX;
          for (const root of inline.roots) {
            const equation: EquationBlock = { kind: "equation", id: id(), revision: 0, equation: { root, display: true }, align: inline.align ?? "center", ...(Math.abs(scale - 1) >= 0.02 ? { scale } : {}) };
            pushBlock(equation, inline, true);
          }
          break;
        }
      }
    }
    cut();
    // A break at the end = an empty line after it, which text that ends with "\v" has. A
    // paragraph with no surviving content still occupies vertical space — but an image-only
    // paragraph shouldn't add a stray empty line.
    if (runs.length > 0) flushPara();
    else if (trailingBreak || !lineOpen) blocks.push(paraOf([]));
    noteHolders(blocks, style.pageBreakBefore === true && !start?.length, floating);

    const kept = objectPPr(style);
    if (kept) for (const b of blocks) if (b.kind === "image" || b.kind === "shape") b.carried = { ...b.carried, ...kept };

    // Spacing belongs to the ORIGINAL paragraph: first split keeps the space
    // before, last keeps the space after, seams between splits hug.
    const parts = blocks.filter((b) => b.kind === "paragraph" || objects.has(b));
    parts.forEach((b, i) => {
      const own = { spaceBeforePx: i > 0 ? 0 : style.spaceBeforePx, spaceAfterPx: i < parts.length - 1 ? 0 : style.spaceAfterPx };
      if (b.kind === "paragraph") return void Object.assign(b.style, own);
      const spacing = objectSpacing({ ...style, ...own }, objects.get(b)?.line, "heightPx" in b ? b.heightPx : undefined, objects.get(b)?.effect);
      if (spacing && b.kind !== "table") b.spacing = spacing;
    });
    const paragraphs = blocks.filter((b): b is Paragraph => b.kind === "paragraph");
    paragraphs.forEach((p, i) => {
      // What follows an image inside a list item is the SAME item: only the first split
      // is numbered. Continuation lines drop list membership (no marker, no
      // counter bump) and restore the level indent so they align under the text.
      if (i > 0 && p.style.list) {
        delete p.style.list;
        p.style.indentLeftPx = round2(p.style.indentLeftPx + listLevelIndentPx);
      }
    });
    notePieces(parts, behindBreak);
    // w14:paraId/textId belong to the source <w:p> — give them to its FIRST model
    // paragraph; a split leaves continuation pieces without an id.
    if (paragraphs[0]) {
      if (ir.paraId) paragraphs[0].paraId = ir.paraId;
      if (ir.textId) paragraphs[0].textId = ir.textId;
    }
    // Resolve this paragraph's bookmark markers to model positions. A page break or an
    // image splits a w:p into several blocks, so each marker goes to the one that was being
    // filled at its place in the XML, or to the end of the last when none came after it.
    if (ir.bookmarkMarkers && blocks[0]) {
      const lengthOf = (b: Block): number => (b.kind === "paragraph" ? textOfRuns(b.runs).length : 0);
      for (const m of ir.bookmarkMarkers) {
        const cut = cuts[Math.min(m.inlineIndex ?? 0, cuts.length - 1)]!;
        const next = blocks.findIndex((b, k) => k >= cut.block && b.kind === "paragraph");
        const home = blocks[next]?.kind === "paragraph" ? blocks[next]! : (paragraphs.at(-1) ?? blocks[0]!);
        const offset = next === cut.block ? cut.offset : next >= 0 ? 0 : lengthOf(home);
        const pos: DocPosition = { blockId: home.id, offset: Math.min(offset, lengthOf(home)) };
        const open = openBookmarks.get(media) ?? new Map<string, typeof bookmarks>();
        openBookmarks.set(media, open);
        if (m.kind === "start" && m.name) {
          const one = { name: m.name, start: pos };
          bookmarks.push(one);
          open.set(m.id, [...(open.get(m.id) ?? []), one]);
        } else if (m.kind === "end") {
          const one = open.get(m.id)?.pop();
          if (one) one.end = pos;
        }
      }
    }
    return blocks;
  }

  /** Word gives a display formula a line of its own only where nothing else is on that line, and
   *  else sets it in the line. So these become inline, and of the others the spaces beside them go. */
  function apart(all: IRInline[], numbered: boolean): (IRInline | undefined)[] {
    if (!all.some((x) => x.kind === "mathPara")) return all;
    const out: (IRInline | undefined)[] = [...all];
    /** The spaces on one side of it, up to the end of the line, or undefined if there is more. */
    const beside = (i: number, step: 1 | -1): number[] | undefined => {
      const blank: number[] = [];
      for (let j = i + step; ; j += step) {
        const x = all[j];
        if (!x) return step > 0 || !numbered ? blank : undefined;
        if (x.kind === "break") return blank;
        if (x.kind === "mathPara" || (x.kind !== "run" && "anchored" in x && x.anchored)) continue;
        if (x.kind !== "run" || x.props.footnoteId !== undefined || x.props.endnoteId !== undefined) return undefined;
        const breaks = x.text.includes("\v");
        const near = breaks ? x.text.split("\v").at(step > 0 ? 0 : -1)! : x.text;
        if (/[^ ]/.test(near)) return undefined;
        if (near) blank.push(j);
        if (breaks) return blank;
      }
    };
    all.forEach((x, i) => {
      if (x.kind !== "mathPara") return;
      const [before, after] = x.props?.linkRelId !== undefined || x.props?.linkAnchor !== undefined || x.sdtPath ? [] : [beside(i, -1), beside(i, 1)];
      if (!before || !after) {
        const { roots, align: _, ...rest } = x;
        out[i] = { ...rest, kind: "mathInline", root: { type: "row", children: roots.flatMap((r) => r.children) } };
        return;
      }
      for (const j of [...before, ...after]) {
        const run = out[j] as Extract<IRInline, { kind: "run" }> | undefined;
        const text = run?.text.replace(j < i ? / +$/ : /^ +/, "");
        out[j] = run && text ? { ...run, text } : undefined;
      }
    });
    return out;
  }

  function mapImage(
    inline: Extract<IRInline, { kind: "image" }>,
    media: MediaStore,
    paraAlign: ParaStyle["align"],
  ): ImageBlock | undefined {
    const src = media.resolve(inline.relId);
    if (!src) return undefined; // media store already warned
    if (inline.widthEmu === undefined || inline.heightEmu === undefined) {
      warnings.add("images-unsized", "An image without explicit dimensions was skipped.");
      return undefined;
    }
    const image: ImageBlock = {
      kind: "image",
      id: id(),
      revision: 0,
      src,
      widthPx: round2(emuToPx(inline.widthEmu)),
      heightPx: round2(emuToPx(inline.heightEmu)),
      align: inline.anchorAlign ?? (paraAlign === "justify" ? "left" : paraAlign),
    };
    // Linked ("Link to File") image: keep the external URL as the portable handle
    // (src is a live-but-non-portable copy of it). Export re-emits r:link.
    const externalUrl = media.externalUrl(inline.relId);
    if (externalUrl) image.externalSrc = externalUrl;
    // a:srcRect crop insets (fractions), rounded for a stable round-trip.
    if (inline.crop) {
      image.crop = {
        left: round4(inline.crop.left), top: round4(inline.crop.top),
        right: round4(inline.crop.right), bottom: round4(inline.crop.bottom),
      };
    }
    // a:xfrm@rot rotation (degrees), rounded like the shape rotation.
    if (inline.rotationDeg !== undefined) image.rotation = round2(inline.rotationDeg);
    // Anchored with square/tight wrap → an honest float; the model flows
    // following text around it.
    if (inline.anchored && inline.anchorWrap === "square") image.wrap = "square";
    if (inline.anchorXml) image.carried = carriedAnchor(inline.anchorXml, image.align);
    // wrapNone anchor → absolutely-positioned behind/in-front image: no flow
    // height, no reflow. Mutually exclusive with `wrap` (parser sets at most one).
    if (inline.anchorFloat) {
      const a = inline.anchorFloat;
      image.anchor = {
        behind: a.behind,
        offsetXPx: round2(emuToPx(a.offsetXEmu)),
        offsetYPx: round2(emuToPx(a.offsetYEmu)),
        relFromH: a.relFromH,
        relFromV: a.relFromV,
        ...(a.decorative ? { decorative: true } : {}),
        ...(a.z !== undefined ? { z: a.z } : {}),
      };
    }
    if (inline.alt) image.alt = inline.alt;
    // wp14:anchorId/editId — persistent drawing identity, preserved verbatim.
    if (inline.anchorId || inline.editId) {
      image.drawingId = {
        ...(inline.anchorId ? { anchorId: inline.anchorId } : {}),
        ...(inline.editId ? { editId: inline.editId } : {}),
      };
    }
    return image;
  }

  const KNOWN_PRESETS = new Set<ShapePreset>(["rect", "roundRect", "ellipse", "triangle", "diamond", "rightArrow", "leftArrow", "line", "pentagon", "hexagon", "star5", "parallelogram", "trapezoid", "upArrow", "downArrow"]);
  const KNOWN_DASHES = new Set<ShapeDash>(["solid", "dash", "dot", "dashDot", "lgDash"]);

  /** The geometry/style fields shared by a leaf shape and a group member — enough to
   *  build a `ShapeBlock` (id, geometry, size, rotation, fill, stroke, text, and a
   *  nested `group`). Size/anchor/wrap/drawingId that only a top-level shape carries
   *  are added by {@link mapShape}. */
  interface ShapeCoreParts {
    preset: string;
    adjust?: Record<string, number>;
    custom?: ShapePath;
    widthEmu?: number;
    heightEmu?: number;
    rotationDeg?: number;
    fill?: { color: string } | { none: true };
    stroke?: { color: string; widthPt: number; dash?: string } | { none: true };
    text?: IRBlock[];
    body?: Pick<ShapeTextBody, "insetsPx" | "anchor">;
    group?: IRShapeGroup;
  }

  /** Build a `ShapeBlock` (leaf or group container) from the shared geometry/style
   *  parts. A group container maps its members recursively (nested groups included),
   *  each positioned by its child-space rect. */
  function buildShapeCore(parts: ShapeCoreParts, align: ShapeBlock["align"], media: MediaStore, resolveLink: LinkResolver): ShapeBlock {
    // Recognized presets map through; any other maps to rect (a box) so the shape
    // still round-trips its size/fill/stroke. A group container uses a placeholder
    // rect (never painted) — don't warn about it.
    let preset: ShapePreset = "rect";
    if (KNOWN_PRESETS.has(parts.preset as ShapePreset)) preset = parts.preset as ShapePreset;
    else if (!parts.group) warnings.add("shape-preset-unsupported", `An unsupported shape preset "${parts.preset}" was imported as a rectangle.`);
    const geometry: ShapeBlock["geometry"] = { preset };
    // Adjust handles are only meaningful for the geometry that owns them, so keep
    // them only when the preset mapped through (a rect fallback has none).
    if (parts.adjust && preset === parts.preset) geometry.adjust = parts.adjust;
    // Freeform custom geometry (a:custGeom) — the escape hatch; the preset stays as
    // a schema fallback but the painters/export use this path (PR 7, issue #220).
    if (parts.custom) geometry.custom = parts.custom;
    const shape: ShapeBlock = {
      kind: "shape",
      id: id(),
      revision: 0,
      geometry,
      widthPx: round2(emuToPx(parts.widthEmu ?? 0)),
      heightPx: round2(emuToPx(parts.heightEmu ?? 0)),
      align,
    };
    if (parts.rotationDeg !== undefined) shape.rotation = round2(parts.rotationDeg);
    if (parts.fill) shape.fill = parts.fill;
    if (parts.stroke) {
      if ("none" in parts.stroke) {
        shape.stroke = parts.stroke;
      } else {
        const stroke: ShapeStroke = { color: parts.stroke.color, widthPt: round2(parts.stroke.widthPt) };
        if (parts.stroke.dash && KNOWN_DASHES.has(parts.stroke.dash as ShapeDash) && parts.stroke.dash !== "solid") {
          stroke.dash = parts.stroke.dash as ShapeDash;
        }
        shape.stroke = stroke;
      }
    }
    // Text box body (wps:txbx → w:txbxContent). The model text body is a paragraph
    // flow (like a table cell); map the nested blocks and keep the paragraphs. Of a
    // table those of its cells stay, and a formula stands in a line. The rest is dropped.
    if (parts.text && parts.text.length > 0) {
      const flow = (b: Block): Block[] => {
        if (b.kind === "table") {
          warnings.add("shape-table-text", "Tables in text boxes aren't supported. Their text stays, one cell below the other.");
          return b.rows.flatMap((r) => r.cells.flatMap((c) => c.blocks.flatMap(flow)));
        }
        if (b.kind !== "equation") return [b];
        const p = emptyParagraph();
        return [{ ...p, runs: [{ text: "￼", style: { ...p.runs[0]!.style, equation: { ...b.equation, display: false } } }] }];
      };
      const mapped = mapBlocks(parts.text, media, resolveLink).flatMap(flow);
      const paras = mapped.filter((b): b is Paragraph => b.kind === "paragraph");
      if (paras.length < mapped.length) {
        warnings.add("shape-text-nonpara-dropped", "A text box contained non-paragraph content (e.g. a picture) that was dropped — only paragraphs are supported.");
      }
      if (paras.length > 0) shape.text = { blocks: paras, ...parts.body };
    }
    // Group container (wpg:wgp): map the child coordinate space + members recursively.
    // A member without an explicit a:xfrm/a:ext has a zero-size rect — skip it (with a
    // warning) rather than emitting an invisible 0×0 shape, mirroring the unsized guard
    // in mapShape for a top-level shape.
    if (parts.group) {
      const g = parts.group;
      shape.group = {
        childOffsetXPx: round2(emuToPx(g.childOffXEmu)),
        childOffsetYPx: round2(emuToPx(g.childOffYEmu)),
        childExtentXPx: round2(emuToPx(g.childExtXEmu)),
        childExtentYPx: round2(emuToPx(g.childExtYEmu)),
        children: g.children.flatMap((c) => {
          if (!c.widthEmu || !c.heightEmu) {
            warnings.add("shape-group-child-unsized", "A grouped shape member without explicit dimensions (no a:xfrm/a:ext) was skipped.");
            return [];
          }
          return [{
            xPx: round2(emuToPx(c.xEmu)),
            yPx: round2(emuToPx(c.yEmu)),
            shape: buildShapeCore(c, "left", media, resolveLink),
          }];
        }),
      };
    }
    return shape;
  }

  function mapShape(
    inline: Extract<IRInline, { kind: "shape" }>,
    paraAlign: ParaStyle["align"],
    media: MediaStore,
    resolveLink: LinkResolver,
  ): ShapeBlock | undefined {
    if (inline.widthEmu === undefined || inline.heightEmu === undefined) {
      warnings.add("shapes-unsized", "A drawing shape without explicit dimensions was skipped.");
      return undefined;
    }
    const align = inline.anchorAlign ?? (paraAlign === "justify" ? "left" : paraAlign);
    const shape = buildShapeCore(inline, align, media, resolveLink);
    // Anchored square/tight wrap → an honest float (text flows beside it).
    if (inline.anchored && inline.anchorWrap === "square") shape.wrap = "square";
    if (inline.anchorXml) shape.carried = carriedAnchor(inline.anchorXml, align);
    // wrapNone anchor → absolutely-positioned behind/in-front shape: no flow height,
    // no reflow. Mutually exclusive with `wrap` (parser sets at most one).
    if (inline.anchorFloat) {
      const a = inline.anchorFloat;
      shape.anchor = {
        behind: a.behind,
        offsetXPx: round2(emuToPx(a.offsetXEmu)),
        offsetYPx: round2(emuToPx(a.offsetYEmu)),
        relFromH: a.relFromH,
        relFromV: a.relFromV,
        ...(a.decorative ? { decorative: true } : {}),
        ...(a.z !== undefined ? { z: a.z } : {}),
      };
    }
    if (inline.alt) shape.alt = inline.alt;
    // wp14:anchorId/editId — persistent drawing identity, preserved verbatim.
    if (inline.anchorId || inline.editId) {
      shape.drawingId = {
        ...(inline.anchorId ? { anchorId: inline.anchorId } : {}),
        ...(inline.editId ? { editId: inline.editId } : {}),
      };
    }
    return shape;
  }

  /** A note's number stands where the file says; if it says nothing, it is raised. */
  const raised = (props: IRRunProps): boolean => props.vertAlign === undefined && !resolver.has(props.styleId);

  function mapRun(rawText: string, effective: IRRunProps, resolveLink: LinkResolver, sdtPath?: string[], fieldId?: string): Run {
    // "\t" is preserved — the layout engine positions it at the paragraph's tab
    // stops (or the default interval); no flattening to spaces.
    let text = rawText;
    const style = mapCharStyle(effective);
    // Hebrew or Arabic of a file without w:rtl is so meant: saving doesn't add it (see withDirections).
    if (effective.rtl === undefined && hasRtlChars(text)) style.rtl = false;
    if (effective.linkUrl) style.link = effective.linkUrl;
    else if (effective.linkRelId) {
      const url = resolveLink(effective.linkRelId);
      if (url) style.link = url;
      else warnings.add("links-unresolved", "A hyperlink target could not be resolved and was dropped.");
    } else if (effective.linkAnchor) {
      style.link = `#${effective.linkAnchor}`; // in-document bookmark
    }
    if (style.link !== undefined && !style.link.startsWith("#") && !style.underline) style.carried = { ...style.carried, [PLAIN_LINK]: "" };
    if (effective.footnoteId !== undefined) {
      // The ref run's TEXT is its number (the engine paints it at page bottom);
      // numbers are sequential in document order, matching the editor's convention.
      text = footnoteNumber(effective.footnoteId, effective.noteMark) || text;
      style.footnoteRef = `fn${effective.footnoteId}`;
      if (raised(effective)) style.verticalAlign = "super";
    }
    if (effective.endnoteId !== undefined) {
      // Same as footnotes, but the engine paints these at the document end.
      text = endnoteNumber(effective.endnoteId, effective.noteMark) || text;
      style.endnoteRef = `en${effective.endnoteId}`;
      if (raised(effective)) style.verticalAlign = "super";
    }
    if (effective.noteMark) style.noteMark = true;
    if (sdtPath && sdtPath.length > 0) {
      style.sdtPath = sdtPath;
      // Checkbox glyphs arrive in symbol fonts (MS Gothic / Wingdings private
      // chars) — normalize to the Unicode glyphs the editor toggles between. A
      // checkbox is always a leaf control, so key on the innermost id.
      const sdt = sdts[sdtPath[sdtPath.length - 1]!];
      if (sdt?.type === "checkbox" && text.length > 0 && !holdsEmptySdt(text, style)) {
        text = sdt.checked ? "☒" : "☐";
        if (/^\s*"?(?:Wingdings|Webdings|Symbol)/i.test(style.fontFamily)) style.fontFamily = DEFAULT_CHAR.fontFamily;
      }
    }
    if (fieldId) style.fieldId = fieldId; // inline built-in field result run
    // Character-style reference (w:rStyle) — kept for round-trip + "what style?"
    // UI; the concrete formatting is already baked above. collectUsedStyleIds
    // picks the same id up from the IR so the stylesheet builder includes it.
    if (effective.styleId) style.charStyleId = effective.styleId;
    return { text, style };
  }

  // -------------------------------------------------------------------------
  // Tables — cells are full block stories; gridSpan maps to colSpan.

  /** A model cell with its source IR (null for padding) and grid position —
   *  the border/shading pass needs the position; row spans make it non-trivial. */
  interface PlacedCell {
    cell: TableCell;
    ir: IRTableCell | null;
    startRow: number;
    startCol: number;
    colSpan: number;
    gap?: boolean;
    /** A cell right below can continue it. */
    merges?: boolean;
    /** The last one that continues it, which has the line below it. */
    last?: IRTableCell;
  }

  /** Collapse the OOXML border/shading cascade onto one placed cell. Borders are
   *  set only when the table carries border info at SOME layer (style, table, or
   *  any cell) — otherwise left absent so the renderer draws its default grid. */
  function styleCell(
    p: PlacedCell,
    ir: IRTable,
    styled: ResolvedTableStyle,
    hasBorderInfo: boolean,
    width: number,
    rowCount: number,
    conds: ReadonlyMap<TableCell, TableLayer["lines"]>,
  ): void {
    const rowSpan = p.cell.rowSpan ?? 1;
    const pos: CellPosition = {
      top: p.startRow === 0,
      bottom: p.startRow + rowSpan - 1 === rowCount - 1,
      left: p.startCol === 0,
      right: p.startCol + p.colSpan - 1 === width - 1,
    };
    // cell over table over table-style — but tri-state (issue #150): the most
    // specific layer that DEFINES shading wins, and an explicit clear (null) at
    // that layer suppresses the inherited fill instead of falling through. `??`
    // would skip a null, so pick the first DEFINED (non-undefined) layer.
    const shd = firstDefinedShd(p.ir?.shd, ir.shd, styled.shd);
    if (shd === null) p.cell.shadingCleared = true;
    else if (shd) p.cell.shading = shd;
    if (hasBorderInfo) {
      const { bottom: _, ...borders } = p.ir?.borders ?? {};
      const bottom = (p.last ?? p.ir)?.borders?.bottom;
      const src: BorderSources = { conds: conds.get(p.cell), cell: { ...borders, ...(bottom ? { bottom } : {}) }, table: mergeBorders(ir.borders, ir.rows[p.startRow]?.borders), style: styled.borders };
      p.cell.borders = resolveCellBorders(src, pos);
    }
  }

  const saysAnything = (b: IRBlock): boolean =>
    b.kind === "paragraph" ? b.inlines.some((x) => (x.kind === "run" ? /\S/.test(x.text) : x.kind !== "break")) : b.kind !== "table" || b.rows.some((r) => r.cells.some((c) => c.blocks.some(saysAnything)));

  function mapTable(ir: IRTable, media: MediaStore, resolveLink: LinkResolver): TableBlock {
    // Column count: the widest row by grid columns. Merge-continuation cells are
    // still present in their rows (each covered row carries a w:vMerge cell), so
    // every row sums to the full width before we drop them. What a row leaves out beyond
    // the grid and all cells isn't there.
    const ends = ir.rows.map((r) => r.cells.reduce((s, c) => s + Math.max(1, c.gridSpan), r.gapBefore ?? 0));
    const last = ends.reduce((a, b) => Math.max(a, b), Math.max(1, ir.colWidthsTwips?.length ?? 0));
    const width = ends.reduce((most, end, i) => Math.max(most, Math.min(last, end + (ir.rows[i]!.gapAfter ?? 0))), 1);

    const conds = new Map<TableCell, TableLayer["lines"]>();
    const buildCell = (irCell: IRTableCell, row: number, col: number): TableCell => {
      const around = inCell;
      const layer = (inCell = tableLayers(ir.styleId, ir.look, row, col, ir.rows.length, width));
      const blocks: Block[] = [];
      for (const b of irCell.blocks) {
        const mapped: Block[] =
          b.kind === "paragraph"
            ? mapParagraph(b, media, resolveLink)
              : b.kind === "bibliography"
              ? [bibliography(b)]
              : [mapTable(b, media, resolveLink)]; // nested table — model renders one level
        // Block-level control inside a cell: stamp every produced model block.
        if (b.sdtPath) for (const mb of mapped) mb.sdtPath = b.sdtPath;
        if (b.fieldId) for (const mb of mapped) mb.fieldId = b.fieldId;
        for (const m of mapped) blocks.push(m);
      }
      inCell = around;
      const cell: TableCell = { id: id(), blocks: blocks.length > 0 ? blocks : [emptyParagraph()] };
      if (layer.lines.length > 0) conds.set(cell, layer.lines);
      if (irCell.gridSpan > 1) cell.colSpan = irCell.gridSpan;
      // Cell-margin cascade: this cell's w:tcMar over the table's w:tblCellMar
      // over that of its style and Word's defaults, resolved per side (a cell may set only top/bottom).
      const side = (s: "top" | "right" | "bottom" | "left"): number =>
        irCell.marginTwips?.[s] ?? ir.rows[row]?.cellMarginTwips?.[s] ?? ir.cellMarginTwips?.[s] ?? layer.marginTwips[s];
      cell.margin = marginTwipsToPx({ top: side("top"), right: side("right"), bottom: side("bottom"), left: side("left") });
      if (irCell.preferredWidth) {
        cell.preferredWidth =
          irCell.preferredWidth.type === "pct"
            ? { type: "pct", px: irCell.preferredWidth.frac }
            : { type: "abs", px: round2(twipsToPx(irCell.preferredWidth.twips)) };
      }
      if (irCell.vAlign) cell.vAlign = irCell.vAlign;
      if (irCell.textDirection) cell.textDirection = irCell.textDirection;
      if (irCell.noWrap) cell.noWrap = true;
      if (irCell.fitText) cell.fitText = true;
      if (irCell.hideMark) cell.hideMark = true;
      return cell;
    };

    // owner[col] = the last cell in column `col` (HTML rowspan). A w:vMerge="continue"
    // cell is dropped and bumps its owner's rowSpan; the row simply omits a cell for
    // those columns.
    const owner = new Array<PlacedCell | undefined>(width);
    const placedRows: PlacedCell[][] = ir.rows.map((irRow, ri) => {
      const placed: PlacedCell[] = [];
      let col = 0;
      const place = (p: Omit<PlacedCell, "startRow" | "startCol">): void => {
        const cell = { ...p, startRow: ri, startCol: col };
        placed.push(cell);
        owner.fill(cell, col, col + p.colSpan);
        col += p.colSpan;
      };
      // The columns that a row leaves out are a cell without borders here (see `isGap`).
      const gap = (columns: number | undefined): void => {
        if (columns) place({ cell: { id: id(), blocks: [emptyParagraph()], borders: {}, ...(columns > 1 ? { colSpan: columns } : {}) }, ir: null, colSpan: columns, gap: true });
      };
      gap(irRow.gapBefore);
      for (const irCell of irRow.cells) {
        if (col >= width) break; // overflow beyond the declared grid — drop
        const span = Math.max(1, Math.min(irCell.gridSpan, width - col));
        const above = owner[col];
        // Without one as wide right above it, Word shows it as a cell of its own.
        if (irCell.vMerge === "continue" && above?.merges && above.startCol === col && above.colSpan === span && above.startRow + (above.cell.rowSpan ?? 1) === ri) {
          if (irCell.blocks.some(saysAnything)) warnings.add("merged-cell-text", "Cells that are merged with the one above them had text, which Word doesn't show either. It was left out.");
          above.cell.rowSpan = (above.cell.rowSpan ?? 1) + 1;
          above.last = irCell;
          col += span;
        } else place({ cell: buildCell(irCell, ri, col), ir: irCell, colSpan: span, merges: !!irCell.vMerge });
      }
      // A row can end early without saying so.
      if (col < width) irRow.props = { ...irRow.props, carried: { "w:gridAfter": `<w:gridAfter w:val="${width - col}"/>`, ...irRow.props?.carried } };
      gap(width - col);
      return placed;
    });

    // Borders/shading after all rows so each owner's rowSpan is final.
    const styled = ir.styleId ? tableStyle(ir.styleId) : {};
    // An explicitly-declared (even empty) w:tblBorders/w:tcBorders counts as
    // border info: the author chose "no borders", which must override the
    // renderer's default grid rather than fall through to it.
    const hasBorderInfo =
      !!styled.borders ||
      !!ir.borders ||
      !!ir.bordersSpecified ||
      placedRows.some((row) => row.some((p) => conds.has(p.cell))) ||
      ir.rows.some((r) => r.borders || r.cells.some((c) => c.borders || c.bordersSpecified));
    for (const row of placedRows) for (const p of row) if (!p.gap) styleCell(p, ir, styled, hasBorderInfo, width, ir.rows.length, conds);

    // Rows whose height is only what vertical text needed when we saved the file. The text goes on making room.
    const spanned = placedRows.flatMap((row, ri) => row.filter((p) => isVertical(p.cell)).map((p) => ({ p, rows: Array.from({ length: p.cell.rowSpan ?? 1 }, (_, i) => ri + i) })));
    const roomOf = placedRows.map((row, ri) => (ir.place === undefined || spanned.length === 0 ? undefined : verticalRoom.get(rowPlace(ir.place, ri, placedRows.length, row.map((p) => p.cell)))));
    const madeByUs = (r: number): boolean => ir.rows[r]?.props?.heightRule === "atLeast" && roomOf[r]?.height === ir.rows[r]!.props!.heightTwips;
    const asInWord = new Set(spanned.flatMap(({ rows }) => (rows.every(madeByUs) ? [] : rows)));
    const makingRoom = new Set(spanned.flatMap(({ rows }) => (rows.some((r) => asInWord.has(r)) ? [] : rows)));
    for (const { p, rows } of spanned) {
      const width = p.ir?.preferredWidth;
      if (width && rows.every((r) => makingRoom.has(r)) && roomOf[p.startRow]?.widths.get(p.startCol) === (width.type === "pct" ? `p${Math.round(width.frac * 5000)}` : `d${width.twips}`)) delete p.cell.preferredWidth;
    }
    const rows: TableRow[] = placedRows.map((row, ri) => {
      const out: TableRow = { cells: row.map((p) => p.cell) };
      const irProps = ir.rows[ri]?.props;
      if (irProps) {
        const props: RowProps = {};
        if (irProps.heightTwips !== undefined && irProps.heightRule) {
          props.height = { value: round2(twipsToPx(irProps.heightTwips)), rule: irProps.heightRule };
        }
        if (makingRoom.has(ri)) {
          const own = roomOf[ri]?.own;
          if (own === undefined) delete props.height;
          else props.height = { value: round2(twipsToPx(own)), rule: "atLeast" };
        }
        if (irProps.cantSplit) props.cantSplit = true;
        if (irProps.tblHeader) props.repeatHeader = true;
        if (irProps.carried) props.carried = irProps.carried;
        if (Object.keys(props).length > 0) out.props = props;
      }
      if (!makingRoom.has(ri) && out.cells.some((c) => c.textDirection && c.textDirection !== "lrTbV")) out.props = { ...out.props, carried: { ...out.props?.carried, [CUT_AS_IN_WORD]: "" } };
      return out;
    });
    const table: TableBlock = { kind: "table", id: id(), revision: 0, rows };
    // Table-style reference + active bands (the style itself goes to
    // Document.tableStyles via buildTableStyles; cells are baked above).
    if (ir.styleId) table.styleId = ir.styleId;
    if (ir.carried) table.carried = ir.carried;
    if (ir.styleId) table.carried = { ...table.carried, [LINES_READ]: "" };
    if (ir.look) table.condOverrides = { ...ir.look };
    // Always emit colFractions of the true width: dropped continuation cells mean
    // a row's cell count no longer equals the column count, so the layout engine
    // can't infer the column count from cells.length anymore.
    const ofStyle = tableLayers(ir.styleId, {}, 0, 0, 1, 1).marginTwips;
    const { left, right } = { ...ofStyle, ...ir.cellMarginTwips };
    const columns = columnsOfCells(ir, width, left + right);
    if (columns) table.carried = { ...table.carried, ...carriedGrid(columns) };
    table.colFractions = columnFractions(columns ?? ir.colWidthsTwips, width);
    if (ir.widthMode && ir.widthMode !== "fixed") table.widthMode = ir.widthMode;
    if (ir.asWideAsColumns) asWideAsColumns.add(table.id);
    if (ir.preferredWidthTwips) table.preferredWidth = { type: "px", value: round2(twipsToPx(ir.preferredWidthTwips)) };
    else if (ir.preferredWidthPct) table.preferredWidth = { type: "pct", value: ir.preferredWidthPct };
    if (ir.align && ir.align !== "left") table.align = ir.align;
    // Minor & advanced table props (issue #61): indent + RTL column order drive
    // layout; overlap/caption/description round-trip as metadata.
    const indent = ir.indentTwips ?? tableIndent(ir.styleId);
    if (indent !== undefined && indentOfText && !inCell && !table.align) table.indentPx = round2(twipsToPx(indent) - (rows[0]?.cells[0]?.margin?.left ?? twipsToPx(left)));
    else if (indent) table.indentPx = round2(twipsToPx(indent));
    if (ir.bidiVisual) table.bidiVisual = true;
    if (ir.overlap) table.overlap = ir.overlap;
    if (ir.caption) table.caption = ir.caption;
    if (ir.description) table.description = ir.description;
    // Table-level defaults (w:tblBorders/w:shd/w:tblCellMar). These are cascaded
    // onto the cells above for layout/paint; retained here so export re-emits them
    // at tblPr level (issue #48) rather than only as the baked per-cell copies.
    const defBorders = tableBordersFromIR(ir.borders);
    if (defBorders) table.defaultBorders = defBorders;
    // An explicitly-declared but empty/all-none w:tblBorders ("no borders") still
    // round-trips its container: keep an empty CellBorders so export re-emits the
    // <w:tblBorders/> intent rather than dropping the table-level declaration.
    else if (ir.bordersSpecified) table.defaultBorders = {};
    if (ir.shd) table.defaultShading = ir.shd;
    if (ir.cellMarginTwips) {
      table.defaultCellMargin = marginTwipsToPx({ ...ofStyle, ...ir.cellMarginTwips });
    }
    return table;
  }

  // -------------------------------------------------------------------------
  // Section

  function mapSection(ir: IRSection | null): SectionProps {
    if (!ir) return { ...DEFAULT_SECTION, marginPx: { ...DEFAULT_SECTION.marginPx } };
    const section: SectionProps = {
      pageWidthPx:
        ir.pageWidthTwips !== undefined ? round2(twipsToPx(ir.pageWidthTwips)) : DEFAULT_SECTION.pageWidthPx,
      pageHeightPx:
        ir.pageHeightTwips !== undefined ? round2(twipsToPx(ir.pageHeightTwips)) : DEFAULT_SECTION.pageHeightPx,
      marginPx: ir.marginTwips ? marginTwipsToPx(ir.marginTwips) : { ...DEFAULT_SECTION.marginPx },
    };
    if (ir.columns) section.columns = irColumnsToModel(ir.columns);
    if (ir.pageNumberStart !== undefined) section.pageNumberStart = ir.pageNumberStart;
    if (ir.pageNumberFormat) section.pageNumberFormat = ir.pageNumberFormat;
    if (ir.headerDistTwips !== undefined) section.headerDistancePx = round2(twipsToPx(ir.headerDistTwips));
    if (ir.footerDistTwips !== undefined) section.footerDistancePx = round2(twipsToPx(ir.footerDistTwips));
    if (ir.pageBorders) section.pageBorders = irPageBordersToModel(ir.pageBorders);
    if (ir.lineNumbering) section.lineNumbering = irLineNumberingToModel(ir.lineNumbering);
    if (ir.breakType) section.breakType = ir.breakType;
    if (ir.carried) section.carried = ir.carried;
    return section;
  }

  return {
    asWideAsColumns,
    mapBlocks,
    mapSection,
    emptyParagraph,
    // Realize EVERY defined numbering definition (not just referenced ones) so a
    // list style authored in the editor survives save→reopen before it's applied.
    lists: () => {
      for (const numId of numbering.keys()) listDefFor(numId);
      return Object.fromEntries(usedLists);
    },
    // Without an end it is a point.
    bookmarks: () => Object.fromEntries(bookmarks.map(({ name, start, end }): [string, BookmarkRange] => [name, { start, end: end ?? start }])),
    footnoteRefs: () => footnoteOrder.map((docxId) => ({ docxId, noteId: `fn${docxId}` })),
    endnoteRefs: () => endnoteOrder.map((docxId) => ({ docxId, noteId: `en${docxId}` })),
    keptSections: () => keptSections,
    tocFields: () => [...tocBlocks].map(([{ instruction }, blockIds]) => ({ instruction, blockIds })),
  };
}

// ---------------------------------------------------------------------------
// Lists (numbering.xml IR → model ListDefinition)

const NUM_FORMAT_MAP: Record<string, ListNumberFormat> = {
  decimal: "decimal",
  decimalZero: "decimal",
  lowerLetter: "lowerLetter",
  upperLetter: "upperLetter",
  lowerRoman: "lowerRoman",
  upperRoman: "upperRoman",
  bullet: "bullet",
};

/** What a picture's paragraph says besides, for its `carried`. */
function objectPPr({ keepWithNext, keepLinesTogether, ...indent }: ParaStyle): Carried | undefined {
  const { indentLeftPx, indentRightPx, indentFirstLinePx } = indent;
  const out: Carried = {
    ...(keepWithNext ? { "w:keepNext": "<w:keepNext/>" } : {}),
    ...(keepLinesTogether ? { "w:keepLines": "<w:keepLines/>" } : {}),
    ...(indentLeftPx || indentRightPx || indentFirstLinePx ? { "w:ind": indentXml({ indentLeftPx, indentRightPx: indentRightPx ?? 0, indentFirstLinePx }) } : {}),
  };
  return Object.keys(out).length > 0 ? out : undefined;
}

/** Notes which of the blocks that a paragraph was divided into have a picture or shape between them, and no page or column break. */
function notePieces(blocks: readonly Block[], behindBreak: ReadonlySet<Block>): void {
  const say = (b: Block, what: string): void => {
    const to = b.kind === "paragraph" ? b.style : b.kind === "image" || b.kind === "shape" ? b : undefined;
    if (to) to.carried = { ...to.carried, [PIECE]: to.carried?.[PIECE] ? `${to.carried[PIECE]} ${what}` : what };
  };
  const inLine = (b: Block): boolean => b.kind === "image" || b.kind === "shape";
  blocks.slice(1).forEach((b, i) => {
    const before = blocks[i]!;
    if (!(inLine(b) || inLine(before)) || !(inLine(b) || b.kind === "paragraph") || !(inLine(before) || before.kind === "paragraph")) return;
    if (b.kind === "paragraph" && (b.style.pageBreakBefore || b.style.columnBreakBefore)) return;
    if (before.kind === "paragraph" && before.style.carried?.[HOLDS] && textOfRuns(before.runs) === "") return; // only a break
    say(before, "after");
    say(b, behindBreak.has(b) ? "before line" : "before");
  });
}

/** Notes where the page breaks of a paragraph were in it. `broken`: it begins on a new page itself. */
function noteHolders(blocks: readonly Block[], broken: boolean, floating: ReadonlySet<Block>): void {
  blocks.forEach((b, i) => {
    if (b.kind !== "paragraph" || !b.style.pageBreakBefore || (broken && i === 0)) return;
    // What floats in front of the break is on the page before it.
    if (textOfRuns(b.runs) !== "" && blocks.slice(0, i).every((x) => floating.has(x))) b.style.carried = { ...b.style.carried, [HOLDS]: "own" };
    if (textOfRuns(b.runs) !== "") return;
    const after = blocks[i + 1];
    if (after?.kind === "paragraph") return;
    b.style.carried = { ...b.style.carried, [HOLDS]: after ? "after" : i > 0 ? "before" : "own" };
  });
}

/** Symbol/Wingdings private-use code points Word uses for bullets → Unicode. */
function bulletGlyph(glyph: string): string {
  if (glyph.length !== 1) return glyph; // already a real char, or multi-char marker
  const code = glyph.charCodeAt(0);
  if (code === 0x00b7) return "•"; // middle dot
  if (code === 0x00a7) return "▪";
  return SYMBOL_BULLETS.find(([n]) => n === code)?.[1] ?? glyph;
}

function buildListDefinition(ir: IRListDefinition): ListDefinition {
  const levels: ListLevel[] = [];
  for (let i = 0; i < 9; i++) {
    levels.push(buildListLevel(ir.levels[i], i));
  }
  return { id: ir.id, levels, ...(ir.carried ? { carried: ir.carried } : {}) };
}

function buildListLevel(ir: IRListDefinition["levels"][number] | undefined, i: number): ListLevel {
  if (!ir) {
    // Hole in the definition — synthesize a sane decimal level so the engine's
    // levels[level] lookup never hits undefined.
    return { format: "decimal", text: `%${i + 1}.`, indentLeftPx: 24 + i * 24, hangingPx: 18, start: 1 };
  }
  const format = NUM_FORMAT_MAP[ir.format] ?? (ir.format === "none" ? "bullet" : "decimal");
  const level: ListLevel = {
    format,
    text: format === "bullet" ? "" : ir.lvlText,
    ...ir.indent,
    start: ir.start,
  };
  if (format === "bullet") {
    level.bulletChar = ir.format === "none" ? "" : bulletGlyph(ir.lvlText);
  }
  if (ir.markerRunProps) {
    const marker = mapCharPatch(ir.markerRunProps);
    if (Object.keys(marker).length > 0) level.markerStyle = marker;
  }
  if (ir.carried) level.carried = ir.carried;
  return level;
}

// Import-side (OOXML w:val → model enum) maps. Intentionally many-to-one
// (start/num→left, end→right, middleDot→dot, hyphen→dash) and NOT the inverse of
// the exporter's TAB_VAL/TAB_LEADER in export/docx/mappings.ts — do not merge.
const TAB_ALIGN: Record<string, TabAlign> = {
  left: "left",
  start: "left",
  num: "left",
  center: "center",
  right: "right",
  end: "right",
  decimal: "decimal",
};
const TAB_LEADER: Record<string, TabLeader> = {
  dot: "dot",
  middleDot: "dot",
  hyphen: "dash",
  underscore: "underscore",
};

/** Raw w:tabs → model TabStop[] (twips → px), sorted by position. */
function mapTabStops(raw: NonNullable<IRParaProps["tabStops"]>): TabStop[] {
  const stops = raw.map((t) => {
    // An explicit clear (issue #154) is a position-only "remove" marker — no align/leader.
    if (t.val === "clear") return { posPx: round2(twipsToPx(t.posTwips)), cleared: true } as TabStop;
    const stop: TabStop = { posPx: round2(twipsToPx(t.posTwips)) };
    const align = t.val ? TAB_ALIGN[t.val] : undefined;
    if (align && align !== "left") stop.align = align;
    const leader = t.leader ? TAB_LEADER[t.leader] : undefined;
    if (leader) stop.leader = leader;
    return stop;
  });
  stops.sort((a, b) => a.posPx - b.posPx);
  return stops;
}

/** Column fractions of length `width` (sum ≈ 1). From w:tblGrid when it matches
 *  the column count, else equal columns. The last cell absorbs rounding. */
function columnFractions(widthsTwips: number[] | undefined, width: number): number[] {
  const fractions =
    widthsTwips && widthsTwips.length === width && widthsTwips.every((w) => w > 0)
      ? (() => {
          const total = widthsTwips.reduce((s, x) => s + x, 0);
          return widthsTwips.map((w) => Math.round((w / total) * 10000) / 10000);
        })()
      : Array.from({ length: width }, () => Math.round((1 / width) * 10000) / 10000);
  fractions[fractions.length - 1] =
    Math.round((1 - fractions.slice(0, -1).reduce((s, f) => s + f, 0)) * 10000) / 10000;
  return fractions;
}

// ---------------------------------------------------------------------------
// Style mapping (pure)

function mapCharStyle(props: IRRunProps): CharStyle {
  const style: CharStyle = { ...DEFAULT_CHAR };
  applyRunProps(style, props);
  if (props.themeFonts && props.themeId) style.carried = { "w:rFonts": props.themeFonts, fonts: fontNames(style), theme: props.themeId };
  return style;
}

/** Fold the full OOXML w:u/@w:val vocabulary onto the small set the model paints.
 *  Heavy/long variants collapse onto their base; "single"/"words"/unknown ⇒
 *  undefined (a plain solid underline — the model's default). */
const UNDERLINE_STYLE_MAP: Record<string, UnderlineStyle> = {
  double: "double",
  thick: "thick",
  dotted: "dotted",
  dottedHeavy: "dotted",
  dash: "dash",
  dashedHeavy: "dash",
  dashLong: "dash",
  dashLongHeavy: "dash",
  dotDash: "dotDash",
  dashDotHeavy: "dotDash",
  dotDotDash: "dotDotDash",
  dashDotDotHeavy: "dotDotDash",
  wave: "wave",
  wavyHeavy: "wave",
  wavyDouble: "wave",
};
function mapUnderlineStyle(raw: string): UnderlineStyle | undefined {
  return UNDERLINE_STYLE_MAP[raw];
}

/** Shared run-property mapping for full CharStyle and partial style-gallery patches. */
function applyRunProps(style: Partial<CharStyle>, props: IRRunProps): void {
  // ascii is the Latin slot the model lays out; hAnsi is its high-ANSI twin (used
  // when ascii is absent). cs/eastAsia are preserved for round-trip only, and only
  // when they name a DISTINCT face: Word writes w:cs (and often w:eastAsia) equal to
  // w:ascii for plain Latin runs, which carries no extra information. An East Asian face named
  // for both is one that was chosen: left out, the saved run would take the document's default
  // for East Asian text (MS PMincho came back as MS Mincho). So would one that has a style with another.
  const latinFont = props.fontAscii ?? props.fontHAnsi;
  if (props.fontAscii) style.fontFamily = `${props.fontAscii}, serif`;
  else if (props.fontHAnsi) style.fontFamily = `${props.fontHAnsi}, serif`;
  if (props.fontCs && props.fontCs !== latinFont) style.fontFamilyComplexScript = `${props.fontCs}, serif`;
  if (props.fontEastAsia && (props.fontEastAsia !== latinFont || props.ownEastAsia || namesEastAsianFont(props.fontEastAsia))) style.fontFamilyEastAsia = `${props.fontEastAsia}, serif`;
  if (props.letterSpacingTwips !== undefined) style.letterSpacingPx = round2(twipsToPx(props.letterSpacingTwips));
  if (props.sizeHalfPoints !== undefined) style.fontSizePx = round2(halfPointsToPx(props.sizeHalfPoints));
  if (props.bold !== undefined) style.bold = props.bold;
  if (props.italic !== undefined) style.italic = props.italic;
  if (props.underline !== undefined) style.underline = props.underline;
  if (props.underline) {
    const us = props.underlineStyle ? mapUnderlineStyle(props.underlineStyle) : undefined;
    if (us) style.underlineStyle = us;
    if (props.underlineColor && props.underlineColor !== "auto") style.underlineColor = `#${props.underlineColor.toLowerCase()}`;
  }
  if (props.strikethrough !== undefined) style.strikethrough = props.strikethrough;
  if (props.color && props.color !== "auto") style.color = `#${props.color.toLowerCase()}`;
  // Tri-state (issue #155): null = explicit "No Color" clear of an inherited char-style
  // highlight → marker (omitting highlightColor); a name → resolved hex.
  if (props.highlight === null) style.highlightCleared = true;
  else if (props.highlight) {
    const hex = HIGHLIGHT_HEX[props.highlight];
    if (hex) style.highlightColor = hex;
  } else if (props.shading) style.highlightColor = props.shading;
  else if (props.shading === null) style.highlightCleared = true;
  if (props.vertAlign === "superscript") style.verticalAlign = "super";
  else if (props.vertAlign === "subscript") style.verticalAlign = "sub";
  // Preserved, never displayed (see CharStyle.hidden). An explicit OFF is kept as well: it
  // may be what makes the text visible, against a style or the document's defaults.
  if (props.vanish !== undefined) style.hidden = props.vanish;
  if (props.caps !== undefined) style.caps = props.caps; // w:caps — all-caps display
  if (props.smallCaps !== undefined) style.smallCaps = props.smallCaps; // w:smallCaps — small capitals
  if (props.rtl !== undefined) style.rtl = props.rtl; // explicit w:rtl="0" clears inherited RTL
  // Minor run typography & effects (w:rPr extras): unit-convert and collapse onto
  // the model's CharStyle fields. Each is additive — only set when present.
  if (props.doubleStrikethrough !== undefined) style.doubleStrikethrough = props.doubleStrikethrough;
  if (props.positionHalfPoints !== undefined) style.positionPx = round2(halfPointsToPx(props.positionHalfPoints));
  if (props.kerningHalfPoints !== undefined) style.kerningMinPx = round2(halfPointsToPx(props.kerningHalfPoints));
  if (props.widthScalePct !== undefined) style.widthScalePct = props.widthScalePct;
  if (props.emphasisMark) {
    const em = mapEmphasisMark(props.emphasisMark);
    if (em) style.emphasisMark = em;
  }
  if (props.outline !== undefined) style.outline = props.outline;
  if (props.shadow !== undefined) style.shadow = props.shadow;
  if (props.emboss !== undefined) style.emboss = props.emboss;
  if (props.imprint !== undefined) style.imprint = props.imprint;
  if (props.snapToGrid !== undefined) style.snapToGrid = props.snapToGrid;
  if (props.noProof !== undefined) style.noProof = props.noProof;
  if (props.lang) style.lang = props.lang;
  if (props.runBorder) {
    const b = runBorderFromIR(props.runBorder);
    if (b) style.runBorder = b;
  }
  if (props.fitTextTwips !== undefined && props.fitTextTwips > 0) style.fitTextPx = round2(twipsToPx(props.fitTextTwips));
  if (props.symbol) {
    // Symbol glyph (w:sym): keep the marker for round-trip AND set the font so the
    // decoded code point paints in the symbol face (e.g. Wingdings), not body text.
    style.symbol = { font: props.symbol.font, char: props.symbol.char };
    style.fontFamily = `${props.symbol.font}, sans-serif`;
  }
}

/** Fold the OOXML w:em vocabulary onto the model's set; unknown values drop. */
const EMPHASIS_MARK_MAP: Record<string, EmphasisMark> = {
  dot: "dot",
  comma: "comma",
  circle: "circle",
  underDot: "underDot",
};
function mapEmphasisMark(raw: string): EmphasisMark | undefined {
  return EMPHASIS_MARK_MAP[raw];
}

/** IR content controls → model SdtProps (shapes match; copy defined fields). */
export function mapSdts(ir: Record<string, IRSdtProps>): Record<string, SdtProps> {
  const out: Record<string, SdtProps> = {};
  for (const [id, p] of Object.entries(ir)) {
    const props: SdtProps = { type: p.type };
    if (p.alias !== undefined) props.alias = p.alias;
    if (p.tag !== undefined) props.tag = p.tag;
    if (p.placeholder) props.placeholder = true;
    if (p.temporary) props.temporary = true;
    if (p.listItems !== undefined) props.listItems = p.listItems;
    if (p.dateFormat !== undefined) props.dateFormat = p.dateFormat;
    if (p.checked !== undefined) props.checked = p.checked;
    if (p.checkedSymbol !== undefined) props.checkedSymbol = p.checkedSymbol;
    if (p.uncheckedSymbol !== undefined) props.uncheckedSymbol = p.uncheckedSymbol;
    if (p.lockContent) props.lockContent = true;
    if (p.lockControl) props.lockControl = true;
    if (p.carried) props.carried = p.carried;
    if (p.object) props.object = p.object;
    out[id] = props;
  }
  return out;
}

/** Patch-only style mappers: a NamedStyle carries each style's OWN deltas —
 *  the editor resolves basedOn chains itself. Theme-indirected fields are
 *  skipped (the resolver already baked them into the runs). */
function mapCharPatch(props: IRRunProps): Partial<CharStyle> {
  const out: Partial<CharStyle> = {};
  applyRunProps(out, props);
  return out;
}

function mapParaPatch(props: IRParaProps): Partial<ParaStyle> {
  const out: Partial<ParaStyle> = {};
  applyParaProps(out, props);
  if (props.pageBreakBefore !== undefined) out.pageBreakBefore = props.pageBreakBefore;
  if (props.outlineLevel !== undefined) out.outlineLevel = props.outlineLevel;
  return out;
}

/** Whether automatic space replaces a paragraph's own in the document being imported. Not with
 *  w:doNotUseHTMLParagraphAutoSpacing. Set at the start of an import, which never awaits. */
let autoSpacing = true;
export const setAutoSpacing = (on: boolean): void => {
  autoSpacing = on;
};

/** Whether an object's line has the font of its run: not in the compatibility modes of Word
 *  before 2013. Set as autoSpacing. */
let runSetsLine = true;
export const setRunSetsLine = (on: boolean): void => {
  runSetsLine = on;
};

/** Whether the mark of a paragraph that ends with a page break stays on the page before it. Not
 *  with w:splitPgBreakAndParaMark. Set as autoSpacing. */
let markBeforeBreak = true;
export const setMarkBeforeBreak = (on: boolean): void => {
  markBeforeBreak = on;
};

/** The rows that only have the height that their vertical text needs in Word. Set as autoSpacing. */
let verticalRoom: ReadonlyMap<string, RowRoom> = new Map();
export const setVerticalRoom = (said = ""): void => {
  verticalRoom = readRooms(said);
};
const isVertical = (cell: TableCell): boolean => !!cell.textDirection && cell.textDirection !== "lrTb" && cell.textDirection !== "lrTbV";

/** Shared paragraph-property mapping for full ParaStyle and partial style-gallery
 *  patches — mirrors applyRunProps for w:rPr. The full mapper layers defaults +
 *  its three extra fields (pageBreakBefore/outlineLevel/namedStyle) on top. */
function applyParaProps(out: Partial<ParaStyle>, props: IRParaProps): void {
  if (props.align) out.align = props.align;
  if (props.direction) out.direction = props.direction;
  if (props.lineHeight !== undefined) out.lineHeight = round4(props.lineHeight); // 218/240 rounded to 0.91 is a point more on a page
  // "auto" carries a multiplier and clears any fixed rule; exact/atLeast set one.
  if (props.lineRule === "exact" || props.lineRule === "atLeast") {
    out.lineRule = props.lineRule;
    if (props.lineExactTwips !== undefined) out.lineHeightPx = round2(twipsToPx(props.lineExactTwips));
  }
  if (props.spaceBeforeTwips !== undefined) out.spaceBeforePx = round2(twipsToPx(props.spaceBeforeTwips));
  if (props.spaceAfterTwips !== undefined) out.spaceAfterPx = round2(twipsToPx(props.spaceAfterTwips));
  // Auto-spacing (issue #160): bake a concrete approximation into the px field (Word
  // ignores the explicit value when autospacing is on) and keep the flag for export.
  // The layout works out what it comes to.
  if (props.spaceBeforeAuto !== undefined) {
    out.spaceBeforeAuto = props.spaceBeforeAuto;
    if (props.spaceBeforeAuto && autoSpacing) out.spaceBeforePx = AUTO_PARA_SPACING_PX;
  }
  if (props.spaceAfterAuto !== undefined) {
    out.spaceAfterAuto = props.spaceAfterAuto;
    if (props.spaceAfterAuto && autoSpacing) out.spaceAfterPx = AUTO_PARA_SPACING_PX;
  }
  if (props.indentLeftTwips !== undefined) out.indentLeftPx = round2(twipsToPx(props.indentLeftTwips));
  if (props.indentRightTwips !== undefined) out.indentRightPx = round2(twipsToPx(props.indentRightTwips));
  if (props.indentFirstLineTwips !== undefined)
    out.indentFirstLinePx = round2(twipsToPx(props.indentFirstLineTwips));
  if (props.keepWithNext !== undefined) out.keepWithNext = props.keepWithNext;
  if (props.keepLinesTogether !== undefined) out.keepLinesTogether = props.keepLinesTogether;
  // Keep explicit false (w:contextualSpacing w:val="0") so a paragraph/style can
  // clear an inherited `true` through the cascade.
  if (props.contextualSpacing !== undefined) out.contextualSpacing = props.contextualSpacing;
  if (props.tabStops) out.tabStops = mapTabStops(props.tabStops);
  const pb = paraBordersFromIR(props.borders);
  // Tri-state (issue #153): real edges → borders; a w:pBdr present with no drawable
  // edge (empty / all-nil) → an explicit clear marker so export re-emits the empty
  // w:pBdr against a bordered named style instead of the style's box returning.
  if (pb) out.borders = pb;
  else if (props.bordersSpecified) out.bordersCleared = true;
  // w:shd tri-state (issue #147): a `null` resolved fill is an explicit clear —
  // record the marker and omit `shading` (which stays a concrete-fill-only field)
  // so the export can re-emit `<w:shd w:val="clear" w:fill="auto"/>` against a
  // named style that carries a fill. A concrete fill maps to `shading` as before.
  if (props.shd === null) out.shadingCleared = true;
  else if (props.shd !== undefined) out.shading = props.shd;
  mapMinorParaProps(props, out);
}

/** Minor w:pPr props (issue #62) shared by the full-paragraph and style-patch
 *  mappers. Each is a direct passthrough (no unit conversion). */
function mapMinorParaProps(props: IRParaProps, out: Partial<ParaStyle>): void {
  if (props.widowControl !== undefined) out.widowControl = props.widowControl;
  if (props.suppressLineNumbers !== undefined) out.suppressLineNumbers = props.suppressLineNumbers;
  if (props.textAlignment !== undefined) out.textAlignment = props.textAlignment;
  if (props.mirrorIndents !== undefined) out.mirrorIndents = props.mirrorIndents;
  if (props.adjustRightInd !== undefined) out.adjustRightInd = props.adjustRightInd;
  // Unmodeled CJK / hyphenation toggles (issue #161) — round-trip-only, no layout effect.
  if (props.snapToGrid !== undefined) out.snapToGrid = props.snapToGrid;
  if (props.suppressAutoHyphens !== undefined) out.suppressAutoHyphens = props.suppressAutoHyphens;
  if (props.kinsoku !== undefined) out.kinsoku = props.kinsoku;
  if (props.overflowPunct !== undefined) out.overflowPunct = props.overflowPunct;
  if (props.wordWrap !== undefined) out.wordWrap = props.wordWrap;
  if (props.topLinePunct !== undefined) out.topLinePunct = props.topLinePunct;
  if (props.autoSpaceDE !== undefined) out.autoSpaceDE = props.autoSpaceDE;
  if (props.autoSpaceDN !== undefined) out.autoSpaceDN = props.autoSpaceDN;
}

/** A style that numbers its paragraphs. As with a paragraph's own list, the level's indent
 *  comes on top of the style's here. */
function numberByStyle(para: Partial<ParaStyle>, ref: NonNullable<ParaStyle["list"]>, list: ListDefinition): void {
  para.list = ref;
  const own = round2((para.indentLeftPx ?? 0) - (list.levels[Math.min(ref.level, list.levels.length - 1)]?.indentLeftPx ?? 0));
  if (own > 0) para.indentLeftPx = own;
  else delete para.indentLeftPx;
  delete para.indentFirstLinePx;
}

/** styles.xml → editor Stylesheet. ALL defined paragraph and character styles
 *  are carried over (not just the ones in use) so a style authored in the editor
 *  survives a save→reopen even before it's applied to any content — matching
 *  Word, which keeps style definitions regardless of use. Display names come from
 *  w:name; generated documents use opaque numeric styleIds. */
export function buildStylesheet(data: StylesData, lists: Record<string, ListDefinition> = {}): Stylesheet | undefined {
  const include = new Set<string>();
  for (const def of data.styles.values()) {
    if (def.type === "paragraph" || def.type === "character") include.add(def.id);
  }
  if (include.size === 0) {
    // The defaults alone say how text looks in Word. Ours for new documents would be in their way.
    // Of a file without styles we write empty ones, which say nothing.
    const says = (props: object): boolean => Object.values(props).some((v) => v !== undefined);
    if (!data.carried?.["w:docDefaults"] || !(says(data.docDefaultsRun) || says(data.docDefaultsPara))) return undefined;
    const ours = defaultStylesheet();
    return { ...ours, styles: ours.styles.map((s) => (s.id === ours.defaultStyleId ? { ...s, char: mapCharPatch(data.docDefaultsRun), para: mapParaPatch(data.docDefaultsPara) } : s)), carried: data.carried };
  }

  const styles: NamedStyle[] = [];
  for (const id of include) {
    const def = data.styles.get(id)!;
    const isChar = def.type === "character";
    const style: NamedStyle = {
      id,
      name: def.name ?? id,
      type: isChar ? "character" : "paragraph",
      char: mapCharPatch(def.rPr),
      para: isChar ? {} : mapParaPatch(def.pPr),
    };
    const list = !isChar && def.pPr.list ? lists[def.pPr.list.numId] : undefined;
    if (list) numberByStyle(style.para, { listId: list.id, level: def.pPr.list!.level }, list);
    if (def.carried) style.carried = def.carried;
    // basedOn is kept only when it resolves to an included style of the same kind.
    if (def.basedOnId && include.has(def.basedOnId) && data.styles.get(def.basedOnId)?.type === def.type) {
      style.basedOn = def.basedOnId;
    }
    styles.push(style);
  }
  // Default style first — the gallery reads top-to-bottom.
  styles.sort((a, b) =>
    a.id === data.defaultParaStyleId ? -1 : b.id === data.defaultParaStyleId ? 1 : a.name.localeCompare(b.name),
  );
  return { styles, defaultStyleId: data.defaultParaStyleId ?? styles[0]!.id, ...(data.carried ? { carried: data.carried } : {}) };
}

/** styles.xml table styles → Document.tableStyles. ALL defined table styles are
 *  carried over (not just used ones) so an authored table style survives a
 *  save→reopen before being applied. Each w:tblStylePr conditional band maps to a
 *  TableCond; the whole-table base comes from the style's own rPr/pPr/tblBorders/tblShd. */
export function buildTableStyles(data: StylesData): Record<string, TableStyle> | undefined {
  const include = new Set<string>();
  for (const def of data.styles.values()) if (def.type === "table") include.add(def.id);
  if (include.size === 0) return undefined;

  const condProps = (rPr: IRRunProps, pPr: IRParaProps, borders: IRBorders | undefined, shd: string | undefined): TableCondProps => {
    const cp: TableCondProps = {};
    const char = mapCharPatch(rPr);
    if (Object.keys(char).length > 0) cp.char = char;
    const para = mapParaPatch(pPr);
    if (Object.keys(para).length > 0) cp.para = para;
    const cb = cellBordersFromIR(borders);
    if (cb) cp.borders = cb;
    if (shd !== undefined) cp.shading = shd;
    return cp;
  };

  const out: Record<string, TableStyle> = {};
  for (const id of include) {
    const def = data.styles.get(id)!;
    const conds: Partial<Record<TableCond, TableCondProps>> = {
      wholeTable: condProps(def.rPr, def.pPr, def.tblBorders, def.tblShd),
    };
    for (const [cond, c] of Object.entries(def.tblStylePr ?? {})) {
      conds[cond as TableCond] = condProps(c.rPr, c.pPr, c.borders, c.shd);
    }
    const style: TableStyle = { id, name: def.name ?? id, conds };
    if (def.basedOnId && include.has(def.basedOnId)) style.basedOn = def.basedOnId;
    if (def.rowBandSize !== undefined) style.rowBandSize = def.rowBandSize;
    if (def.colBandSize !== undefined) style.colBandSize = def.colBandSize;
    // One that isn't the default has no say about padding, whatever its name (see `createTableLayers`).
    const plain = def.name?.toLowerCase() === "normal table" && data.defaultTableStyleId !== id;
    const carried = { ...def.carried, ...def.tableCarried, ...(plain ? { [NOT_DEFAULT]: "" } : {}) };
    if (Object.keys(carried).length > 0) style.carried = carried;
    out[id] = style;
  }
  return out;
}

function mapParaStyle(props: IRParaProps): ParaStyle {
  const style: ParaStyle = { ...DEFAULT_PARA };
  applyParaProps(style, props);
  if (props.pageBreakBefore) style.pageBreakBefore = true;
  if (props.outlineLevel !== undefined) style.outlineLevel = props.outlineLevel;
  if (props.styleId) style.namedStyle = props.styleId;
  return style;
}
