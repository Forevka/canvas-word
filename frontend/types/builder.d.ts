// Public type surface for @forevka/wordcanvas/builder — the fluent
// programmatic document composer. Hand-written, self-contained (model types
// come from ./model, shared with wordcanvas.d.ts).
//
//   import { DocumentBuilder } from "@forevka/wordcanvas/builder";
//   const b = await DocumentBuilder.fromTemplate(templateBytes);
//   const doc = b.paragraph(data.title).withStyle("Heading1").build();
//
// Works in the browser (live preview via WordCanvas.setDocument) and in Node
// (server-side DOCX/PDF generation via the export subpath).

import type { CellBorder, CellBorders, CellMargin, CharStyle, Document, DrawingAnchor, EmphasisMark, FieldSpec, LineNumbering, ListLevel, ListNumberFormat, NamedStyle, PageNumFmt, ParaBorders, ParaStyle, SdtProps, SectionBreakType, ShapeFill, ShapePath, ShapePreset, ShapeStroke, Stylesheet, TableBlock, TableBorders, TableCell, TableCondOverrides, TableStyle, TabStop, TextWatermark, UnderlineStyle } from "./model.js";

import type { CitationItem, CitationOrder, CitationStyleId, Source } from "./citations.js";
import type { TocOptions } from "./generate-toc.js";

export type { CitationItem, CitationOrder, CitationStyleId, Source } from "./citations.js";
export type { TocOptions } from "./generate-toc.js";
export type { Block, CharStyle, Document, FieldSpec, IfOp, NamedStyle, PageNumFmt, ParaStyle, SdtProps, SdtType, Stylesheet, TableCondOverrides, TableStyle, TabStop } from "./model.js";

// ---------------------------------------------------------------------------
// Units

/** Inches → px @96dpi. */
export declare function inches(n: number): number;
/** Centimeters → px @96dpi. */
export declare function cm(n: number): number;
/** Points (1/72in) → px @96dpi. */
export declare function pt(n: number): number;
/** Twips (1/20pt) → px @96dpi. */
export declare function twips(n: number): number;

export interface PageSize {
  pageWidthPx: number;
  pageHeightPx: number;
}

/** Common page sizes in px @96dpi. */
export declare const PAGE_SIZES: Record<"Letter" | "Legal" | "A4" | "A3" | "Tabloid", PageSize>;
export type PageSizeName = keyof typeof PAGE_SIZES;

/** Base64-encode image bytes as a portable data: URL. */
export declare function bytesToDataUrl(bytes: Uint8Array | ArrayBuffer, mime: string): string;

// ---------------------------------------------------------------------------
// Options

export interface BuilderWarning {
  code: string;
  message: string;
}

export interface CreateOptions {
  pageSize?: PageSizeName | PageSize;
  margins?: Partial<{ top: number; right: number; bottom: number; left: number }>;
  /** Start from a custom stylesheet (default: the editor's default gallery). */
  stylesheet?: Stylesheet;
  /** Deterministic id namespace (tests); default is a random per-builder seed. */
  idSeed?: string;
}

export interface TemplateOptions {
  /** Keep the template's body content and append after it (default: discard —
   *  the template contributes styles, lists, page setup, and bands). */
  keepBody?: boolean;
  idSeed?: string;
}

/** A watermark: text (as Word's "DRAFT" unless told otherwise: grey Calibri, diagonal,
 *  semi-transparent, as large as fits), or a picture (washed out unless `washout: false`). */
export type WatermarkOptions =
  | ({ text: string } & Partial<Omit<TextWatermark, "kind" | "text">>)
  | { src: string | { data: Uint8Array | ArrayBuffer; mime: string }; widthPx: number; heightPx: number; washout?: boolean; notOnFirst?: boolean };

export interface PageSetup {
  pageSize?: PageSizeName | PageSize;
  orientation?: "portrait" | "landscape";
  margins?: Partial<{ top: number; right: number; bottom: number; left: number }>;
  columns?: { count: number; gapPx?: number };
  headerDistancePx?: number;
  footerDistancePx?: number;
  pageNumberStart?: number;
  /** How the section's page numbers look. Default 1, 2, 3. */
  pageNumberFormat?: PageNumFmt;
  /** How the last section begins: "nextPage" (default), "evenPage", "oddPage" or
   *  "continuous", right below the section before it. */
  breakType?: SectionBreakType;
  /** Line numbers in the margin. */
  lineNumbering?: LineNumbering;
}

/** The section that `sectionBreak()` ends. */
export interface SectionBreakOptions {
  pageSize?: PageSizeName | PageSize;
  orientation?: "portrait" | "landscape";
  margins?: Partial<{ top: number; right: number; bottom: number; left: number }>;
  /** Newspaper columns; null = one column. */
  columns?: { count: number; gapPx?: number } | null;
  pageNumberStart?: number;
  /** How the section's page numbers look. Default 1, 2, 3. */
  pageNumberFormat?: PageNumFmt;
  /** How the section begins (default "nextPage"). */
  breakType?: SectionBreakType;
  /** Line numbers in the margin. Default: as the document has them. */
  lineNumbering?: LineNumbering;
  header?: (s: StoryBuilder) => void;
  footer?: (s: StoryBuilder) => void;
  headerFirst?: (s: StoryBuilder) => void;
  footerFirst?: (s: StoryBuilder) => void;
  headerEven?: (s: StoryBuilder) => void;
  footerEven?: (s: StoryBuilder) => void;
}

export interface BandOptions {
  /** Which page band variant: default (all pages), first page, or even pages. */
  variant?: "default" | "first" | "even";
}

export interface ImageOptions {
  /** Required — the builder runs in Node too, where images can't be measured. */
  widthPx: number;
  heightPx: number;
  align?: "left" | "center" | "right";
  wrap?: "block" | "square";
  /** Crop insets (OOXML a:srcRect), each a 0..1 fraction trimmed off that edge. */
  crop?: { left: number; top: number; right: number; bottom: number };
  /** Clockwise rotation in degrees (OOXML a:xfrm@rot); omit for none. */
  rotation?: number;
  /** Linked ("Link to File") image — bytes stay outside the document (a:blip r:link). */
  linked?: boolean;
}

export interface ShapeOptions {
  /** Box the preset geometry is drawn into (required — no DOM auto-measure). */
  widthPx: number;
  heightPx: number;
  align?: "left" | "center" | "right";
  /** 'block' (default): own line. 'square': floats per align, text wraps beside. */
  wrap?: "block" | "square";
  /** Behind the text or in front of it, which doesn't make room for it. Wins over `wrap`. */
  anchor?: DrawingAnchor | undefined;
  /** Solid fill (CSS hex) or explicit no-fill; omit for the theme-neutral default. */
  fill?: ShapeFill;
  /** Solid outline (CSS hex + point width, optional `dash`) or explicit no-outline;
   *  omit for default. */
  stroke?: ShapeStroke;
  /** Clockwise rotation in degrees (a:xfrm@rot); omit for none. */
  rotation?: number;
  /** Raw a:avLst adjust guides (name → number) for parametric presets. */
  adjust?: Record<string, number>;
  /** Text box body — one paragraph per string, rendered read-only inside the box. */
  text?: string[];
  /** Freeform custom geometry (OOXML a:custGeom) — a path of segments in normalized
   *  box coordinates (0–1); when present it replaces the preset. */
  path?: ShapePath["segments"];
}

/** One member of a {@link ShapeGroupOptions} — a preset shape at its local rect
 *  within the group box, with the same fill / outline / rotation / adjust / text. */
export interface ShapeGroupChildOptions {
  preset: ShapePreset;
  xPx: number;
  yPx: number;
  widthPx: number;
  heightPx: number;
  fill?: ShapeFill;
  stroke?: ShapeStroke;
  rotation?: number;
  adjust?: Record<string, number>;
  text?: string[];
  /** Makes this member a group of its own; its other properties than the box are ignored. */
  group?: { children: ShapeGroupChildOptions[] };
}

export interface ShapeGroupOptions {
  /** The group box (the single resize lever) — members scale with it. */
  widthPx: number;
  heightPx: number;
  align?: "left" | "center" | "right";
  wrap?: "block" | "square";
  /** The member shapes (≥1), each at its local rect within the group box. */
  children: ShapeGroupChildOptions[];
}

export interface ListItem {
  text: string;
  /** Nesting level 0..8 (default 0, or ListOptions.level). */
  level?: number;
  style?: Partial<CharStyle>;
}

export interface ListOptions {
  kind?: "bullet" | "number";
  /** Reference an existing list definition (e.g. one carried by the template). */
  listId?: string;
  level?: number;
}

export interface CellSpec {
  text?: string;
  colSpan?: number;
  rowSpan?: number;
  /** Background fill (CSS color). */
  shading?: string;
  borders?: CellBorders;
  margin?: CellMargin;
  /** Char formatting for the cell's text. */
  style?: Partial<CharStyle>;
  align?: ParaStyle["align"];
  /** Preferred cell width (w:tcW): absolute px or percent of table width. */
  preferredWidth?: { px: number; type: "abs" | "pct" };
  /** No fill, though the table or its style has one. Ignored if `shading` is set. */
  shadingCleared?: boolean;
  /** Where the content stands in a cell that is taller (default "top"). */
  vAlign?: "top" | "center" | "bottom";
  /** "tbRl" and "btLr" turn the text (default "lrTb"). */
  textDirection?: "lrTb" | "tbRl" | "btLr" | "lrTbV" | "tbRlV" | "tbLrV";
  noWrap?: boolean;
  /** Fit the text to the width of the cell (w:tcFitText). */
  fitText?: boolean;
  /** The row may be lower than an empty line (w:hideMark). */
  hideMark?: boolean;
}

export type CellContent = string | CellSpec;
export type CellOptions = Omit<CellSpec, "text">;

/** Options for `TableBuilder.row()`. */
export interface RowOptions {
  /** Height in px, see `heightRule`. */
  height?: number;
  /** "atLeast" (default) grows with the content, "exact" cuts it off. */
  heightRule?: "atLeast" | "exact";
  /** Never split the row between two pages. */
  cantSplit?: boolean;
  /** Repeat the row at the top of every page the table goes on to. For the first rows. */
  header?: boolean;
}

/** Formatting for the cells of a table, for `.tableStylePreset()`. What a cell sets itself wins. */
export interface TableStylePreset {
  /** Make the first row bold, or as `headerChar` says, with `headerShading`. */
  headerRow?: boolean;
  headerChar?: Partial<CharStyle>;
  headerShading?: string;
  borders?: CellBorders;
  shading?: string;
  /** The fill of every other row. */
  stripeShading?: string;
}

export interface TableOptions {
  /** Column widths as fractions of the content width (normalized to sum 1). */
  colFractions?: number[];
  /** Bold every run in the first row. */
  headerRow?: boolean;
  /** Apply a registered builder-only table-style PRESET by name (baked into cells).
   *  Mutually exclusive with `styleId` — if both are given, `styleId` wins. */
  style?: string;
  /** Reference a REAL table style (DocumentBuilder.tableStyle) and bake its effective
   *  per-cell formatting onto the cells while keeping the styleId for docx round-trip. */
  styleId?: string;
  /** Which conditional bands of the referenced styleId are active (w:tblLook). */
  condOverrides?: TableCondOverrides;
  /** Column sizing strategy (w:tblLayout): "fixed" (default), "autofitContents", "autofitWindow". */
  widthMode?: "fixed" | "autofitContents" | "autofitWindow";
  /** Borders of the table and between its cells, for cells that don't set their own. */
  borders?: TableBorders;
  /** Fill of every cell that doesn't set its own (CSS color). */
  shading?: string;
  /** Inner margins of every cell that doesn't set its own. */
  cellMargin?: CellMargin;
  /** Distance from the left edge of the text, px. */
  indent?: number;
  /** Columns from right to left. */
  bidiVisual?: boolean;
  /** Whether a floating table may cover another (default "overlap"). */
  overlap?: "never" | "overlap";
  /** For people who can't see the table: its title and what it shows. */
  caption?: string;
  description?: string;
}

export interface EquationOptions {
  /** Horizontal placement of the display equation (default "center"). */
  align?: "left" | "center" | "right";
  /** Uniform size multiplier (drag-to-resize), default 1. Clamped to [0.25, 4]. */
  scale?: number;
  /** Put "(1)" at the right margin, counted through the document (default false). */
  numbered?: boolean;
  /** With `numbered`: a name for the number, for `crossReference(name)` to show. */
  bookmark?: string;
}

export interface CaptionOptions {
  /** The caption stands above what comes next, as is usual for tables, and stays on its page.
   *  Default: it belongs to what came before. */
  above?: boolean;
  /** Put the number of the last heading of this level (1–9) before the caption's: "Figure 2-1".
   *  The headings must be numbered, see `numberHeadings()`. */
  chapterLevel?: number;
  /** What stands between the chapter's number and its own: "Figure 2-1" (default) or "Figure 2.1". */
  numberSeparator?: "-" | ".";
  /** What stands before the text, unless the text begins with its own: "Figure 1: Text" (default),
   *  "Figure 1. Text" or "Figure 1 – Text". */
  titleSeparator?: ": " | ". " | " – ";
  /** A name for the label and number, for `crossReference(name)` to show: "Figure 1". */
  bookmark?: string;
  /** The text after the number is a placeholder: one click selects it, without the number. */
  placeholder?: boolean;
}

/** 1, 1.1, 1.1.1; I., A., 1.; or Chapter 1, 1.1. */
export type HeadingNumbering = "decimal" | "outline" | "chapter";

/** Options for `listOfCaptions()`. */
export interface CaptionListOptions {
  /** The entries lead to their captions (default true). */
  hyperlink?: boolean;
  /** What leads to the page number (default "dot"). */
  leader?: "dot" | "dash" | "underscore" | "none";
}

export interface SpacingOptions {
  before?: number;
  after?: number;
  lineHeight?: number;
  /** Fixed line-spacing rule (docx w:lineRule). Set `lineHeightPx` alongside it. */
  lineRule?: "exact" | "atLeast";
  /** Fixed line height in px — used with `lineRule`. */
  lineHeightPx?: number;
  /** Word's automatic spacing, instead of `before` and `after`. */
  beforeAuto?: boolean;
  afterAuto?: boolean;
}

export interface IndentOptions {
  left?: number;
  right?: number;
  firstLine?: number;
}

// ---------------------------------------------------------------------------
// Scopes

/** Block-scope surface shared by the document body, header/footer bands, and
 *  table cells. Methods append eagerly and return the scope (or a paragraph
 *  scope that delegates back), so chains never need a seal step. */
export declare class StoryBuilder {
  paragraph(text?: string, style?: Partial<CharStyle>): ParagraphBuilder<this>;
  table(rows: CellContent[][], opts?: TableOptions): this;
  table(build: (t: TableBuilder) => void, opts?: TableOptions): this;
  image(src: string | { data: Uint8Array | ArrayBuffer; mime: string }, opts: ImageOptions): this;
  /** A drawing shape (preset geometry: rect/ellipse/line) with an optional fill + outline. */
  shape(preset: ShapePreset, opts: ShapeOptions): this;
  /** A grouped-shapes container (OOXML wpg:wgp) — member shapes that move/scale as one. */
  shapeGroup(opts: ShapeGroupOptions): this;
  list(items: (string | ListItem)[], opts?: ListOptions): this;
  bulletList(items: (string | ListItem)[]): this;
  numberedList(items: (string | ListItem)[]): this;
  /** A display (block) equation from a LaTeX source (e.g. `\frac{a}{b}`). */
  equation(latex: string, opts?: EquationOptions): this;
  /** A display (block) equation from a presentation-MathML string. */
  equationMathml(mathml: string, opts?: EquationOptions): this;
  /** A caption: "Figure 1: A bridge", in the style "Caption". It is numbered with the others
   *  that have its label, wherever they are in the document. */
  caption(label: string, text?: string, opts?: CaptionOptions): this;
  /** The NEXT block starts a new page. */
  pageBreak(): this;
  /** The NEXT block starts a new newspaper column. */
  columnBreak(): this;
  /** Bookmark all paragraphs that the callback adds. */
  bookmarkRange(name: string, build: (s: this) => void): this;
  /** Put all blocks that the callback adds into one content control. */
  contentControlRange(props: SdtProps, build: (s: this) => void): this;
}

/** Paragraph scope. Char formatting (bold/color/font/…) patches every run
 *  already in the paragraph and becomes the default for later text() runs;
 *  mixed formatting uses text(t, { …patch }). Any block-starting call pops
 *  back to the parent scope. */
export declare class ParagraphBuilder<P extends StoryBuilder> {
  /** Apply a named style: sets the reference and patches exactly the fields
   *  the style defines. Direct formatting applied AFTER this call wins. */
  withStyle(id: string): this;
  /** Append a run. Inherits the scope's accrued formatting; `style` wins. */
  text(text: string, style?: Partial<CharStyle>): this;
  bold(on?: boolean): this;
  italic(on?: boolean): this;
  /** With a kind of line (default a single one) and a color (default the text's). */
  underline(on?: boolean, opts?: { style?: UnderlineStyle; color?: string }): this;
  strikethrough(on?: boolean): this;
  color(cssColor: string): this;
  highlight(cssColor: string): this;
  /** No highlight, though the character style has one. */
  clearHighlight(): this;
  fontSize(px: number): this;
  font(family: string): this;
  /** The font of Arabic, Hebrew and the like. Kept for Word; the layout uses `font()`. */
  fontComplexScript(family: string): this;
  /** The font of Chinese, Japanese and Korean. Kept for Word; the layout uses `font()`. */
  fontEastAsia(family: string): this;
  /** The language of the text, as BCP-47 tags ("en-US"). */
  lang(opts: { val?: string; eastAsia?: string; bidi?: string }): this;
  letterSpacing(px: number): this;
  /** Kept in the document and in the .docx, but never shown. */
  hidden(on?: boolean): this;
  caps(on?: boolean): this;
  /** Wins over `caps()`. */
  smallCaps(on?: boolean): this;
  /** Rarer formatting; only what is given is applied. */
  effects(opts: {
    doubleStrikethrough?: boolean;
    /** Raise (or lower, if negative), at the same size. */
    positionPx?: number;
    /** Width of the letters in percent, 1 to 600. */
    widthScalePct?: number;
    /** Kerning from this font size on; none without it, as in Word. */
    kerningMinPx?: number;
    emphasisMark?: EmphasisMark;
    outline?: boolean;
    shadow?: boolean;
    emboss?: boolean;
    imprint?: boolean;
    snapToGrid?: boolean;
    /** A box around the text. */
    border?: CellBorder;
    /** The width the text is to fill. */
    fitTextPx?: number;
  }): this;
  /** Append a glyph of a symbol font by its hex code, such as ("Wingdings", "F0E0"). */
  symbol(font: string, charHex: string): this;
  link(url: string): this;
  /** Force this run's text to a right-to-left embedding (OOXML w:rtl). */
  rtl(on?: boolean): this;
  /** Leave the run out of spellcheck. */
  noProof(on?: boolean): this;
  /** Apply a registered character style: bakes its formatting onto the runs AND
   *  sets the w:rStyle reference. Unknown ids are ignored with a warning. */
  charStyle(id: string): this;
  /** Append an INLINE equation from a LaTeX source (a single replaced glyph). */
  inlineEquation(latex: string, style?: Partial<CharStyle>): this;
  /** Append an inline equation from a presentation-MathML string. */
  inlineEquationMathml(mathml: string, style?: Partial<CharStyle>): this;
  // ---- inline content controls (OOXML w:sdt) ----
  /** Append an inline content control wrapping `text` with explicit properties. */
  contentControl(props: SdtProps, text: string, style?: Partial<CharStyle>): this;
  /** A rich-text content control. */
  richTextControl(text: string, opts?: { alias?: string; tag?: string }): this;
  /** A plain-text content control. */
  plainTextControl(text: string, opts?: { alias?: string; tag?: string }): this;
  /** A checkbox content control (☒/☐). */
  checkbox(checked: boolean, opts?: { alias?: string; tag?: string }): this;
  /** A drop-down content control (fixed list of `{ display, value }` items). */
  dropDown(selected: string, items: { display: string; value: string }[], opts?: { alias?: string; tag?: string }): this;
  /** A combo-box content control (list + free text). */
  comboBox(selected: string, items: { display: string; value: string }[], opts?: { alias?: string; tag?: string }): this;
  /** A date-picker content control. */
  dateControl(text: string, dateFormat?: string, opts?: { alias?: string; tag?: string }): this;
  // ---- inline fields (OOXML complex fields) ----
  /** Any built-in field. The methods below are shorter for most. */
  field(spec: FieldSpec, opts?: { now?: Date; style?: Partial<CharStyle> }): this;
  /** The current page number (PAGE field), resolved at layout. */
  pageField(numFmt?: PageNumFmt, opts?: { style?: Partial<CharStyle> }): this;
  /** The total page count (NUMPAGES field), resolved at layout. */
  numPagesField(numFmt?: PageNumFmt, opts?: { style?: Partial<CharStyle> }): this;
  /** The name of the chapter: in a header or footer that of each page, elsewhere the last one
   *  before. `level` is that of the heading a chapter starts with (default 1). `number` gives
   *  its number instead, and `last` the last that starts on a page, not the first. */
  chapterField(level?: number, opts?: { number?: boolean; last?: boolean; style?: Partial<CharStyle> }): this;
  /** A DATE field with a Word/.NET-style format (default "M/d/yyyy"). */
  dateField(format?: string, opts?: { now?: Date }): this;
  /** A TIME field with a Word/.NET-style format (default "h:mm AM/PM"). */
  timeField(format?: string, opts?: { now?: Date }): this;
  /** Cite one or several sources of the document (see DocumentBuilder.sources) by their tags,
   *  or with pages and words around them. What it says follows the document's citation style. */
  citation(items: string | CitationItem | readonly (string | CitationItem)[], opts?: { style?: Partial<CharStyle> }): this;
  /** A custom (host-resolved) field: verbatim instruction + cached result text. */
  customField(instruction: string, resultText: string, opts?: { name?: string; style?: Partial<CharStyle> }): this;
  /** A conditional (IF) field — branch text by comparing two operands. */
  ifField(operandA: string, op: "=" | "<>" | "<" | "<=" | ">" | ">=", operandB: string, ifTrue: string, ifFalse: string): this;
  /** What a letter says to each recipient: the column `name` of the list of recipients. */
  mergeField(name: string, opts?: { style?: Partial<CharStyle> }): this;
  /** A cross-reference to a bookmark: its text, its page ("pageRef"), its paragraph's number
   *  among the headings or in a list ("number"), or "above"/"below" ("position"). It follows
   *  what it refers to. */
  crossReference(bookmarkName: string, opts?: { kind?: "ref" | "pageRef" | "number" | "position"; resultText?: string }): this;
  // ---- bookmarks + notes ----
  /** Append text and bookmark exactly that run's range. */
  bookmark(name: string, text: string, style?: Partial<CharStyle>): this;
  /** Append an auto-numbered footnote (single-paragraph body, or built via callback). */
  footnote(text: string): this;
  footnote(build: (s: StoryBuilder) => void): this;
  /** Append an auto-numbered endnote (collected at the document end). */
  endnote(text: string): this;
  endnote(build: (s: StoryBuilder) => void): this;
  /** Sub/superscript (measured smaller, baseline-shifted). */
  superscript(on?: boolean): this;
  subscript(on?: boolean): this;
  align(align: ParaStyle["align"]): this;
  spacing(opts: SpacingOptions): this;
  indent(opts: IndentOptions): this;
  keepWithNext(on?: boolean): this;
  /** Never split this paragraph across pages/columns (docx w:keepLines). */
  keepTogether(on?: boolean): this;
  /** No space between this paragraph and one of the same style next to it. */
  contextualSpacing(on?: boolean): this;
  /** Base writing direction (OOXML w:bidi); "rtl" lays the paragraph out right-to-left. */
  direction(dir: "ltr" | "rtl"): this;
  /** Outline level 0..8 (TOC levels 1..9) — a TOC entry without a heading style. */
  outlineLevel(level: number): this;
  /** Explicit tab stops (docx w:tabs); stored sorted by position. */
  tabStops(stops: TabStop[]): this;
  /** Paragraph borders (OOXML w:pBdr) — a box around the paragraph; each edge
   *  reuses the table CellBorder value type. */
  borders(borders: ParaBorders): this;
  /** No borders, though the style has them. */
  clearBorders(): this;
  /** Paragraph shading — a CSS fill painted behind the paragraph (OOXML w:shd). */
  shading(cssColor: string): this;
  /** No fill, though the style has one. */
  clearShading(): this;
  /** Make THIS paragraph a list member (OOXML w:numPr) at `level` (0..8) — the
   *  single-paragraph counterpart to the story-level `.list()`, for items that
   *  carry formatting `.list()` cannot express (rich runs, a named style, spacing).
   *  `listId` should reference a definition registered via `.listDefinition()`. */
  listItem(listId: string, level?: number): this;
  /** Out of the list that the paragraph's style has: a heading without a number where
   *  headings are numbered, such as "Preface". Call it after withStyle(). */
  clearList(): this;
  /** `false` lets a single line stand alone at the top or bottom of a page. */
  widowControl(on?: boolean): this;
  /** Leave the paragraph out of line numbering. */
  suppressLineNumbers(on?: boolean): this;
  /** How text of different sizes is aligned within a line, in Word (default "baseline"). */
  textAlignment(v: "top" | "center" | "bottom" | "baseline"): this;
  // Kept for Word, without an effect on the layout here:
  mirrorIndents(on?: boolean): this;
  adjustRightInd(on?: boolean): this;
  snapToGrid(on?: boolean): this;
  suppressAutoHyphens(on?: boolean): this;
  kinsoku(on?: boolean): this;
  overflowPunct(on?: boolean): this;
  wordWrap(on?: boolean): this;
  topLinePunct(on?: boolean): this;
  autoSpaceDE(on?: boolean): this;
  autoSpaceDN(on?: boolean): this;
  /** Escape the paragraph scope explicitly (block-starting calls do it implicitly). */
  end(): P;

  // Delegated block-starting surface (pops this scope):
  paragraph(text?: string, style?: Partial<CharStyle>): ParagraphBuilder<P>;
  table(rows: CellContent[][], opts?: TableOptions): P;
  table(build: (t: TableBuilder) => void, opts?: TableOptions): P;
  image(src: string | { data: Uint8Array | ArrayBuffer; mime: string }, opts: ImageOptions): P;
  shape(preset: ShapePreset, opts: ShapeOptions): P;
  shapeGroup(opts: ShapeGroupOptions): P;
  list(items: (string | ListItem)[], opts?: ListOptions): P;
  bulletList(items: (string | ListItem)[]): P;
  numberedList(items: (string | ListItem)[]): P;
  equation(latex: string, opts?: EquationOptions): P;
  equationMathml(mathml: string, opts?: EquationOptions): P;
  caption(label: string, text?: string, opts?: CaptionOptions): P;
  pageBreak(): P;
  columnBreak(): P;
  bookmarkRange(name: string, build: (s: StoryBuilder) => void): P;
  contentControlRange(props: SdtProps, build: (s: StoryBuilder) => void): P;

  // Document-level delegators (only when the parent is the root builder):
  header(this: ParagraphBuilder<DocumentBuilder>, build: (s: StoryBuilder) => void, opts?: BandOptions): DocumentBuilder;
  footer(this: ParagraphBuilder<DocumentBuilder>, build: (s: StoryBuilder) => void, opts?: BandOptions): DocumentBuilder;
  pageSetup(this: ParagraphBuilder<DocumentBuilder>, setup: PageSetup): DocumentBuilder;
  watermark(this: ParagraphBuilder<DocumentBuilder>, content: string | WatermarkOptions): DocumentBuilder;
  sectionBreak(this: ParagraphBuilder<DocumentBuilder>, opts?: SectionBreakOptions): DocumentBuilder;
  style(this: ParagraphBuilder<DocumentBuilder>, def: NamedStyle): DocumentBuilder;
  defaultStyle(this: ParagraphBuilder<DocumentBuilder>, id: string): DocumentBuilder;
  listDefinition(this: ParagraphBuilder<DocumentBuilder>, id: string, spec: ListDefinitionSpec): DocumentBuilder;
  tableStyle(this: ParagraphBuilder<DocumentBuilder>, def: TableStyle): DocumentBuilder;
  tableStylePreset(this: ParagraphBuilder<DocumentBuilder>, name: string, preset: TableStylePreset): DocumentBuilder;
  tableOfContents(this: ParagraphBuilder<DocumentBuilder>, opts?: TocOptions): DocumentBuilder;
  listOfCaptions(this: ParagraphBuilder<DocumentBuilder>, label?: string, opts?: CaptionListOptions): DocumentBuilder;
  numberHeadings(this: ParagraphBuilder<DocumentBuilder>, kind?: HeadingNumbering): DocumentBuilder;
  build(this: ParagraphBuilder<DocumentBuilder>): Document;
}

export declare class TableBuilder {
  row(cells: CellContent[], rowOpts?: RowOptions): this;
  row(build: (r: RowBuilder) => void, rowOpts?: RowOptions): this;
  rows(data: CellContent[][]): this;
  colFractions(fractions: number[]): this;
  /** The table so far; `.table()` calls it. */
  toBlock(): TableBlock;
}

export declare class RowBuilder {
  /** What `.cell()` has added. */
  readonly cells: TableCell[];
  // The build (callback) overload is listed FIRST so a `(s) => …` arrow binds to it
  // and `s` types as StoryBuilder — CellSpec's fields are all optional, so a function
  // would otherwise match the `content: CellContent` overload and shadow the callback.
  cell(build: (s: StoryBuilder) => void, opts?: CellOptions): this;
  cell(content: CellContent, opts?: CellOptions): this;
}

export interface CitationStyleOptions {
  /** How a numbered style numbers (default "cited"). "alphabet": Ukrainian sources first, then others
   *  in Cyrillic letters, then those in Latin ones. */
  order?: CitationOrder;
}

export interface BibliographyOptions {
  /** Also list the sources that nothing cites. */
  all?: boolean;
  /** Its text; false for none. Default: "References", "Works cited"…, as the style has it. */
  heading?: string | false;
}

/** A list for `.listDefinition()`: bullets, numbers ("1." with the suffix "."), Word's
 *  multilevel list, or up to 9 levels of your own. */
export type ListDefinitionSpec =
  | { kind: "bullet"; char: string }
  | { kind: "number"; format: ListNumberFormat; suffix?: string }
  | { kind: "multilevel" }
  | { levels: ListLevel[] };

/** Root of the fluent builder. Produces the same plain-data Document the
 *  editor renders (WordCanvas.setDocument) and the exporters write. build()
 *  returns a deep clone; the builder stays usable afterwards. */
export declare class DocumentBuilder extends StoryBuilder {
  /** Start from a blank document (default stylesheet, US Letter, 1in margins). */
  static create(opts?: CreateOptions): DocumentBuilder;
  /** Start from a .docx template: its stylesheet, list definitions, page setup,
   *  and header/footer bands carry over (body discarded unless keepBody). */
  static fromTemplate(docx: ArrayBuffer | Uint8Array, opts?: TemplateOptions): Promise<DocumentBuilder>;

  /** Lossy decisions (unknown style ids, template import warnings, …). */
  readonly warnings: readonly BuilderWarning[];
  /** Compose a header band (replaces the variant's existing story). */
  header(build: (s: StoryBuilder) => void, opts?: BandOptions): this;
  footer(build: (s: StoryBuilder) => void, opts?: BandOptions): this;
  /** Merge page geometry onto the section (template values are the base). */
  pageSetup(setup: PageSetup): this;
  /** Put text or a picture behind the text of every page. */
  watermark(content: string | WatermarkOptions): this;
  /** End a section with what has been added since the last break; `opts` describe it. */
  sectionBreak(opts?: SectionBreakOptions): this;
  /** Register (or override) a named style — BEFORE applying it via withStyle(). */
  style(def: NamedStyle): this;
  /** Make a style the default one, for what is added after this. */
  defaultStyle(id: string): this;
  /** Register a list, for `.list(items, { listId: id })` and `.listItem(id)`. */
  listDefinition(id: string, spec: ListDefinitionSpec): this;
  /** Distance of the tab stops after a paragraph's own, px (default 48). */
  defaultTabStop(px: number): this;
  /** Register formatting for the cells of tables, for `.table(rows, { style: name })`. */
  tableStylePreset(name: string, preset: TableStylePreset): this;
  /** Register (or override) a REAL table style (OOXML w:style[type=table]) with
   *  conditional bands. Reference it via .table(rows, { styleId: def.id }). */
  tableStyle(def: TableStyle): this;
  /** Add sources that .citation() refers to by their tag. Text is read as BibTeX, RIS or
   *  CSL-JSON, as reference managers export it. A source without a tag gets one ("Smith2020"). */
  sources(sources: Source | readonly Source[] | string): this;
  /** How sources are cited and listed (default "apa"). A numbered style numbers them as they are
   *  cited, or with `order: "alphabet"` by the alphabet. */
  citationStyle(style: CitationStyleId, opts?: CitationStyleOptions): this;
  /** Insert the list of sources, under a heading in the document's language. It lists what is
   *  cited, also after this call, and follows when that changes. Set .citationStyle() first,
   *  since the heading goes by it. The heading has no number, also where headings are numbered. */
  bibliography(opts?: BibliographyOptions): this;
  /** Set how many words the document should get; the editor shows it next to the word
   *  count. Non-positive values are ignored. */
  wordGoal(words: number): this;
  /** Insert a table of contents. It is filled in at build(), so with headings that are added
   *  after this call, too. */
  tableOfContents(opts?: TocOptions): this;
  /** Insert a list of the captions with this label (default "Figure") and their pages; it is
   *  filled in at build(), and there can be one of each label. */
  listOfCaptions(label?: string, opts?: CaptionListOptions): this;
  /** Number the heading styles as a multilevel list — BEFORE applying them via withStyle(). */
  numberHeadings(kind?: HeadingNumbering): this;
  /** Snapshot the document: deep clone, guaranteed at least one paragraph. */
  build(): Document;
}
