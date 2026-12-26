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

import type { CellBorders, CellMargin, CharStyle, Document, NamedStyle, PageNumFmt, ParaBorders, ParaStyle, SdtProps, SectionBreakType, ShapeFill, ShapePath, ShapePreset, ShapeStroke, Stylesheet, TableCondOverrides, TableStyle, TabStop, TextWatermark } from "./model.js";

import type { CitationItem, CitationStyleId, Source } from "./citations.js";

export type { CitationItem, CitationStyleId, Source } from "./citations.js";
export type { Block, CharStyle, Document, NamedStyle, ParaStyle, Stylesheet, TableCondOverrides, TableStyle, TabStop } from "./model.js";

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
}

export type CellContent = string | CellSpec;
export type CellOptions = Omit<CellSpec, "text">;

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
  /** A name for the label and number, for `crossReference(name)` to show: "Figure 1". */
  bookmark?: string;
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
  underline(on?: boolean): this;
  strikethrough(on?: boolean): this;
  color(cssColor: string): this;
  highlight(cssColor: string): this;
  fontSize(px: number): this;
  font(family: string): this;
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
  /** The current page number (PAGE field), resolved at layout. */
  pageField(numFmt?: PageNumFmt): this;
  /** The total page count (NUMPAGES field), resolved at layout. */
  numPagesField(numFmt?: PageNumFmt): this;
  /** The name of the chapter: in a header or footer that of each page, elsewhere the last one
   *  before. `level` is that of the heading a chapter starts with (default 1). `number` gives
   *  its number instead, and `last` the last that starts on a page, not the first. */
  chapterField(level?: number, opts?: { number?: boolean; last?: boolean; style?: Partial<CharStyle> }): this;
  /** A DATE field with a Word/.NET-style format (default "M/d/yyyy"). */
  dateField(format?: string): this;
  /** A TIME field with a Word/.NET-style format (default "h:mm AM/PM"). */
  timeField(format?: string): this;
  /** Cite one or several sources of the document (see DocumentBuilder.sources) by their tags,
   *  or with pages and words around them. What it says follows the document's citation style. */
  citation(items: string | CitationItem | readonly (string | CitationItem)[], opts?: { style?: Partial<CharStyle> }): this;
  /** A custom (host-resolved) field: verbatim instruction + cached result text. */
  customField(instruction: string, resultText: string): this;
  /** A conditional (IF) field — branch text by comparing two operands. */
  ifField(operandA: string, op: "=" | "<>" | "<" | "<=" | ">" | ">=", operandB: string, ifTrue: string, ifFalse: string): this;
  /** What a letter says to each recipient: the column `name` of the list of recipients. */
  mergeField(name: string): this;
  /** A cross-reference to a bookmark: its text, its page ("pageRef"), its paragraph's number
   *  among the headings or in a list ("number"), or "above"/"below" ("position"). It follows
   *  what it refers to. */
  crossReference(bookmarkName: string, opts?: { kind?: "ref" | "pageRef" | "number" | "position" }): this;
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
  /** Base writing direction (OOXML w:bidi); "rtl" lays the paragraph out right-to-left. */
  direction(dir: "ltr" | "rtl"): this;
  /** Outline level 0..8 (TOC levels 1..9) — a TOC entry without a heading style. */
  outlineLevel(level: number): this;
  /** Explicit tab stops (docx w:tabs); stored sorted by position. */
  tabStops(stops: TabStop[]): this;
  /** Paragraph borders (OOXML w:pBdr) — a box around the paragraph; each edge
   *  reuses the table CellBorder value type. */
  borders(borders: ParaBorders): this;
  /** Paragraph shading — a CSS fill painted behind the paragraph (OOXML w:shd). */
  shading(cssColor: string): this;
  /** Make THIS paragraph a list member (OOXML w:numPr) at `level` (0..8) — the
   *  single-paragraph counterpart to the story-level `.list()`, for items that
   *  carry formatting `.list()` cannot express (rich runs, a named style, spacing).
   *  `listId` should reference a definition registered via `.listDefinition()`. */
  listItem(listId: string, level?: number): this;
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

  // Document-level delegators (only when the parent is the root builder):
  header(this: ParagraphBuilder<DocumentBuilder>, build: (s: StoryBuilder) => void, opts?: BandOptions): DocumentBuilder;
  footer(this: ParagraphBuilder<DocumentBuilder>, build: (s: StoryBuilder) => void, opts?: BandOptions): DocumentBuilder;
  pageSetup(this: ParagraphBuilder<DocumentBuilder>, setup: PageSetup): DocumentBuilder;
  watermark(this: ParagraphBuilder<DocumentBuilder>, content: string | WatermarkOptions): DocumentBuilder;
  sectionBreak(this: ParagraphBuilder<DocumentBuilder>, opts?: SectionBreakOptions): DocumentBuilder;
  style(this: ParagraphBuilder<DocumentBuilder>, def: NamedStyle): DocumentBuilder;
  listOfCaptions(this: ParagraphBuilder<DocumentBuilder>, label?: string, opts?: CaptionListOptions): DocumentBuilder;
  numberHeadings(this: ParagraphBuilder<DocumentBuilder>, kind?: HeadingNumbering): DocumentBuilder;
  build(this: ParagraphBuilder<DocumentBuilder>): Document;
}

export declare class TableBuilder {
  row(cells: CellContent[]): this;
  row(build: (r: RowBuilder) => void): this;
  rows(data: CellContent[][]): this;
  colFractions(fractions: number[]): this;
}

export declare class RowBuilder {
  // The build (callback) overload is listed FIRST so a `(s) => …` arrow binds to it
  // and `s` types as StoryBuilder — CellSpec's fields are all optional, so a function
  // would otherwise match the `content: CellContent` overload and shadow the callback.
  cell(build: (s: StoryBuilder) => void, opts?: CellOptions): this;
  cell(content: CellContent, opts?: CellOptions): this;
}

/** Root of the fluent builder. Produces the same plain-data Document the
 *  editor renders (WordCanvas.setDocument) and the exporters write. build()
 *  returns a deep clone; the builder stays usable afterwards. */
export interface BibliographyOptions {
  /** Also list the sources that nothing cites. */
  all?: boolean;
  /** Its text; false for none. Default: "References", "Works cited"…, as the style has it. */
  heading?: string | false;
}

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
  /** Register (or override) a REAL table style (OOXML w:style[type=table]) with
   *  conditional bands. Reference it via .table(rows, { styleId: def.id }). */
  tableStyle(def: TableStyle): this;
  /** Add sources that .citation() refers to by their tag. Text is read as BibTeX, RIS or
   *  CSL-JSON, as reference managers export it. A source without a tag gets one ("Smith2020"). */
  sources(sources: Source | readonly Source[] | string): this;
  /** How sources are cited and listed (default "apa"). */
  citationStyle(style: CitationStyleId): this;
  /** Insert the list of sources, under a heading in the document's language. It lists what is
   *  cited, also after this call, and follows when that changes. Set .citationStyle() first,
   *  since the heading goes by it. */
  bibliography(opts?: BibliographyOptions): this;
  /** Set how many words the document should get; the editor shows it next to the word
   *  count. Non-positive values are ignored. */
  wordGoal(words: number): this;
  /** Insert a list of the captions with this label (default "Figure") and their pages; it is
   *  filled in at build(), and there can be one of each label. */
  listOfCaptions(label?: string, opts?: CaptionListOptions): this;
  /** Number the heading styles as a multilevel list — BEFORE applying them via withStyle(). */
  numberHeadings(kind?: HeadingNumbering): this;
  /** Snapshot the document: deep clone, guaranteed at least one paragraph. */
  build(): Document;
}
