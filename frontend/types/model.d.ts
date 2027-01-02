// Public document-model types for @forevka/wordcanvas. Hand-written (like
// wordcanvas.d.ts) so the published surface stays self-contained and stable;
// mirrors shared/src/model — the editor, builder, and exporters all consume
// this same plain-data shape.

import type { CitationItem, CitationOrder, CitationStyleId, Source } from "./citations.js";

export type UnderlineStyle = "single" | "double" | "thick" | "dotted" | "dash" | "dotDash" | "dotDotDash" | "wave";
export type EmphasisMark = "dot" | "comma" | "circle" | "underDot";

/** The language of text (OOXML w:lang), each a BCP-47 tag such as "en-US". */
export interface RunLang {
  val?: string;
  eastAsia?: string;
  bidi?: string;
}

export interface CharStyle {
  fontFamily: string;
  /** The typeface of Arabic, Hebrew and the like (OOXML w:rFonts@w:cs). Kept, not used in layout. */
  fontFamilyComplexScript?: string | undefined;
  /** The typeface of Chinese, Japanese and Korean (OOXML w:rFonts@w:eastAsia). Kept, not used in layout. */
  fontFamilyEastAsia?: string | undefined;
  lang?: RunLang | undefined;
  fontSizePx: number;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  /** Absent = "single". */
  underlineStyle?: UnderlineStyle | undefined;
  /** Absent = the color of the text. */
  underlineColor?: string | undefined;
  strikethrough: boolean;
  doubleStrikethrough?: boolean | undefined;
  /** CSS color, e.g. "#202124". */
  color: string;
  /** Hidden text (OOXML w:vanish) — preserved but never laid out or painted. */
  hidden?: boolean;
  letterSpacingPx?: number;
  /** Background highlight (Word's text highlight). */
  highlightColor?: string | undefined;
  /** No highlight, though the character style has one. */
  highlightCleared?: boolean | undefined;
  /** Sub/superscript. */
  verticalAlign?: "sub" | "super" | undefined;
  /** Hyperlink target; linked runs paint blue+underlined. */
  link?: string | undefined;
  /** Footnote reference id — this run is the marker. */
  footnoteRef?: string | undefined;
  /** Endnote reference id: this run is the marker. */
  endnoteRef?: string | undefined;
  /** The note has a mark of its own, which is this run's text, and isn't counted. In the text of a note, without a reference: this stands before the note's number. */
  noteMark?: boolean | undefined;
  /** The field this run is the result of, a key of Document.fields. */
  fieldId?: string | undefined;
  /** Inline content-control ancestry, outer→inner (properties live in
   *  Document.sdts). Runs sharing a path prefix are nested in the same outer
   *  control(s); block-level controls use Block.sdtPath. */
  sdtPath?: string[] | undefined;
  /** Character-style reference (w:rStyle → a type==="character" NamedStyle).
   *  Reference only — concrete formatting stays baked on the run. */
  charStyleId?: string | undefined;
  /** Inline equation payload (OOXML inline m:oMath) — the run is a single U+FFFC
   *  that renders as the laid-out MathML. Block equations use EquationBlock. */
  equation?: MathEquation | undefined;
  /** Explicit right-to-left run (OOXML w:rPr/w:rtl). Forces a bidi-RTL embedding
   *  regardless of the run's characters. Absent = resolve from Unicode bidi classes. */
  rtl?: boolean | undefined;
  /** All-caps display (OOXML w:caps) — letters render uppercased; the model text is
   *  unchanged and the transform is offset-transparent (caret/measurement included). */
  caps?: boolean | undefined;
  /** Small-capitals display (OOXML w:smallCaps) — letters render uppercased, with the
   *  originally-lowercase ones drawn smaller. Takes precedence over `caps`. */
  smallCaps?: boolean | undefined;
  /** Left out of spellcheck (OOXML w:noProof). */
  noProof?: boolean | undefined;
  /** Raised (or lowered, if negative) in px, at the same size (OOXML w:position). */
  positionPx?: number | undefined;
  /** Kerning from this font size on (OOXML w:kern); none without it, as in Word. */
  kerningMinPx?: number | undefined;
  /** Width of the letters in percent, 1 to 600 (OOXML w:w). */
  widthScalePct?: number | undefined;
  emphasisMark?: EmphasisMark | undefined;
  outline?: boolean | undefined;
  shadow?: boolean | undefined;
  emboss?: boolean | undefined;
  imprint?: boolean | undefined;
  /** A box around the run (OOXML w:bdr). */
  runBorder?: CellBorder | undefined;
  /** The width the run is to fill (OOXML w:fitText). */
  fitTextPx?: number | undefined;
  /** False = not on the document grid (OOXML w:snapToGrid). */
  snapToGrid?: boolean | undefined;
  /** A glyph of a symbol font by its hex code (OOXML w:sym). */
  symbol?: { font: string; char: string } | undefined;
}

export interface TabStop {
  /** Position from the margin (or the edge of the column or cell), whatever the paragraph's indent, px. */
  posPx: number;
  align?: "left" | "center" | "right" | "decimal";
  leader?: "none" | "dot" | "dash" | "underscore";
  /** Takes away the stop that the style has here. */
  cleared?: boolean;
}

export interface ParaStyle {
  align: "left" | "center" | "right" | "justify";
  /** Base writing direction (OOXML w:bidi). "rtl" lays the paragraph out
   *  right-to-left: align "left"/"right" read as START/END (mirrored), and
   *  left/right indents swap to start/end. Absent = "ltr". */
  direction?: "ltr" | "rtl";
  /** Line height multiplier (used when `lineRule` is absent/"auto"). */
  lineHeight: number;
  /** Fixed line-spacing rule (docx w:lineRule). Absent = `lineHeight` is a
   *  multiplier. "exact" = the line is exactly `lineHeightPx` tall (taller content
   *  clips); "atLeast" = at least `lineHeightPx`, growing for a taller line. */
  lineRule?: "exact" | "atLeast";
  /** Fixed line height in px — meaningful only alongside `lineRule`. */
  lineHeightPx?: number;
  spaceBeforePx: number;
  spaceAfterPx: number;
  /** Word's automatic spacing; the px values hold what it comes to. */
  spaceBeforeAuto?: boolean;
  spaceAfterAuto?: boolean;
  indentFirstLinePx: number;
  indentLeftPx: number;
  indentRightPx?: number;
  keepWithNext?: boolean;
  keepLinesTogether?: boolean;
  /** Suppress before/after spacing between adjacent same-style paragraphs (docx
   *  w:contextualSpacing) — Word's default for list styles. */
  contextualSpacing?: boolean;
  /** This paragraph starts a new page. */
  pageBreakBefore?: boolean;
  /** It is there only for its `pageBreakBefore`: a page break of Word that nothing comes after
   *  in its paragraph. While it is empty it ends the page before, as in Word: with a "line" of
   *  its own, or at the "end" of what is before it in the paragraph, where it takes no room.
   *  "start": the page break before a paragraph that begins with a picture, which can't say so.
   *  It is at the top of the new page and takes no room there. */
  pageBreakOnly?: "line" | "end" | "start";
  /** All of its text is hidden, but not its mark, so it takes an empty line, as in Word. */
  markShown?: boolean;
  /** This paragraph ends a section: how that section began and what it changes from the
   *  document's page setup. The last section is `Document.section`. */
  sectionBreak?: { type: SectionBreakType; props: SectionPatch } | undefined;
  /** List membership: definition id + level 0..8. */
  list?: { listId: string; level: number } | undefined;
  /** Not in the list that its style has, such as a heading without a number. Ignored if
   *  `list` is set. */
  listCleared?: boolean | undefined;
  /** Named style reference into Document.stylesheet (e.g. "Heading1"). */
  namedStyle?: string;
  /** Effective outline level (OOXML w:outlineLvl), 0-8 = TOC levels 1-9. Absent =
   *  body text. Makes a paragraph a TOC entry without a heading style. */
  outlineLevel?: number;
  columnBreakBefore?: boolean;
  /** An entry of a table of contents or of a list of captions. */
  tocEntry?: TocEntryRef | undefined;
  tabStops?: TabStop[];
  /** Paragraph borders (OOXML w:pBdr) — a box around the paragraph; each edge
   *  reuses the table CellBorder value type. */
  borders?: ParaBorders | undefined;
  /** No borders, though its style has them. */
  bordersCleared?: boolean | undefined;
  /** Paragraph shading fill (OOXML paragraph-level w:shd), a CSS color. */
  shading?: string | undefined;
  /** No fill, though its style has one. */
  shadingCleared?: boolean | undefined;
  /** False = a single line may stand alone at the top or bottom of a page. */
  widowControl?: boolean;
  suppressLineNumbers?: boolean;
  /** How text of different sizes is aligned within a line. Kept for Word; here it stands on one baseline. */
  textAlignment?: "top" | "center" | "bottom" | "baseline";
  // The following are kept for Word and change nothing in the layout.
  mirrorIndents?: boolean;
  adjustRightInd?: boolean;
  snapToGrid?: boolean;
  suppressAutoHyphens?: boolean;
  kinsoku?: boolean;
  overflowPunct?: boolean;
  wordWrap?: boolean;
  topLinePunct?: boolean;
  autoSpaceDE?: boolean;
  autoSpaceDN?: boolean;
}

/** What an entry of a table of contents or of a list of captions points at. */
export interface TocEntryRef {
  targetId: string;
  level: number;
  /** The list it belongs to, a key of `Document.tocs`. Absent = the table of contents. */
  tocId?: string;
  /** The target's list number, which the entry's text starts with. */
  number?: string;
}

/** Resolved per-edge paragraph borders (OOXML w:pBdr). An omitted edge draws no
 *  line. `between` is the inter-paragraph rule. */
export interface ParaBorders {
  top?: CellBorder;
  right?: CellBorder;
  bottom?: CellBorder;
  left?: CellBorder;
  between?: CellBorder;
}

/** Style-homogeneous span of text. */
export interface Run {
  text: string;
  style: CharStyle;
}

export interface Paragraph {
  kind: "paragraph";
  /** Stable unique id. */
  id: string;
  revision: number;
  runs: Run[];
  style: ParaStyle;
  /** The field it is the result of, a key of Document.fields. */
  fieldId?: string | undefined;
  /** The content controls it is in, outer to inner, keys of Document.sdts. */
  sdtPath?: string[] | undefined;
}

/** The space over and under an object on a line of its own, and the spacing of that line, as
 *  of a paragraph. An absent `lineHeight` is 1. */
export interface ObjectSpacing {
  spaceBeforePx: number;
  spaceAfterPx: number;
  lineHeight?: number;
  lineRule?: "exact" | "atLeast";
  lineHeightPx?: number;
  spaceBeforeAuto?: boolean;
  spaceAfterAuto?: boolean;
  /** The font whose height the line spacing goes by; absent = Calibri 11 pt. */
  fontFamily?: string;
  fontSizePx?: number;
  /** How far the object is drawn beyond its box (an outline, a shadow), which its line has room for. */
  effectAbovePx?: number;
  effectBelowPx?: number;
}

export interface ImageBlock {
  kind: "image";
  id: string;
  revision: number;
  /** Alternative text: what it shows, for people who can't see it. */
  alt?: string;
  /** Image URL — use data: URLs for portable documents. */
  src: string;
  /** Content address of the bytes (sha256 hex), when registered. */
  mediaId?: string;
  widthPx: number;
  heightPx: number;
  align: "left" | "center" | "right";
  /** Clockwise rotation in degrees (a:xfrm@rot); absent = none. */
  rotation?: number;
  /** 'block' (default): own line. 'square': floats per align, text wraps. */
  wrap?: "block" | "square";
  /** Absent = no space over or under it. */
  spacing?: ObjectSpacing;
  /** Behind the text or in front of it, which doesn't make room for it. Not with `wrap`. */
  anchor?: DrawingAnchor;
  /** What is cut off each edge, as a fraction of the picture. */
  crop?: { left: number; top: number; right: number; bottom: number };
  /** The address of a picture that isn't in the document. */
  externalSrc?: string;
  /** The field it is the result of, a key of Document.fields. */
  fieldId?: string | undefined;
  /** The content controls it is in, outer to inner, keys of Document.sdts. */
  sdtPath?: string[] | undefined;
}

/** A DrawingML preset shape drawn in the flow like an image, with an optional solid
 *  fill + (optionally dashed) solid stroke and rotation. See ShapeBlock in the model. */
export type ShapePreset =
  | "rect"
  | "roundRect"
  | "ellipse"
  | "triangle"
  | "diamond"
  | "rightArrow"
  | "leftArrow"
  | "line"
  | "pentagon"
  | "hexagon"
  | "star5"
  | "parallelogram"
  | "trapezoid"
  | "upArrow"
  | "downArrow";
export type ShapeDash = "solid" | "dash" | "dot" | "dashDot" | "lgDash";
/** `gradient`: the a:gradFill of a Word file that `color` is the middle of. It is written back. */
export type ShapeFill = { color: string; gradient?: string } | { none: true };
export type ShapeStroke = { color: string; widthPt: number; dash?: ShapeDash } | { none: true };

/** One segment of a freeform custom-geometry path (a:custGeom / a:path). Points are
 *  fractions of the shape box (0–1). */
export type ShapePathSegment =
  | { type: "moveTo"; x: number; y: number }
  | { type: "lineTo"; x: number; y: number }
  | { type: "cubicBezierTo"; x1: number; y1: number; x2: number; y2: number; x: number; y: number }
  | { type: "close" };

/** A freeform custom geometry (a:custGeom). Segments trace a path in normalized box
 *  coordinates (0–1). */
export interface ShapePath {
  segments: ShapePathSegment[];
}

/** A drawing shape's text box body (OOXML wps:txbx) — a nested paragraph flow
 *  rendered read-only inside the shape box. */
export interface ShapeTextBody {
  blocks: Paragraph[];
}

/** A grouped-shapes container (OOXML wpg:wgp): set on `ShapeBlock.group`, it draws
 *  its child drawings composed under the group transform instead of a preset path;
 *  resizing/moving the group transforms the children as one object. */
export interface ShapeGroup {
  children: ShapeGroupChild[];
  /** a:chOff — origin of the child coordinate space (px). */
  childOffsetXPx: number;
  childOffsetYPx: number;
  /** a:chExt — extent of the child coordinate space (px). */
  childExtentXPx: number;
  childExtentYPx: number;
}

/** One member of a {@link ShapeGroup}, at its local rect within the child
 *  coordinate space; `shape` is a leaf shape or a nested group. */
export interface ShapeGroupChild {
  xPx: number;
  yPx: number;
  shape: ShapeBlock;
}

/** Where a drawing stands that is behind the text or in front of it. */
export interface DrawingAnchor {
  /** Behind the text, else in front of it. */
  behind: boolean;
  offsetXPx: number;
  offsetYPx: number;
  relFromH: "page" | "margin" | "column" | "leftMargin" | "rightMargin" | "character";
  relFromV: "page" | "margin" | "paragraph" | "line" | "topMargin" | "bottomMargin";
  decorative?: boolean;
  /** What is higher covers what is lower. Default 0. */
  z?: number;
}

export interface ShapeBlock {
  kind: "shape";
  id: string;
  revision: number;
  /** Alternative text: what it shows, for people who can't see it. */
  alt?: string;
  /** The vector geometry drawn inside the box (a:prstGeom@prst), or a freeform
   *  path when `custom` is present (a:custGeom); `adjust` carries the raw a:avLst
   *  guide values (name → number) for parametric presets. */
  geometry: { preset: ShapePreset; adjust?: Record<string, number>; custom?: ShapePath };
  /** When present, this shape is a GROUP container (OOXML wpg:wgp) that draws its
   *  children composed under the group transform instead of a preset path. */
  group?: ShapeGroup;
  /** Interior fill; absent = the theme-neutral default. */
  fill?: ShapeFill;
  /** Outline; absent = the default outline. */
  stroke?: ShapeStroke;
  /** Text box body (OOXML wps:txbx) rendered read-only inside the box; absent = none. */
  text?: ShapeTextBody;
  widthPx: number;
  heightPx: number;
  align: "left" | "center" | "right";
  /** Clockwise rotation in degrees (a:xfrm@rot); absent = none. */
  rotation?: number;
  /** 'block' (default): own line. 'square': floats per align, text wraps beside. */
  wrap?: "block" | "square";
  /** Absent = no space over or under it. */
  spacing?: ObjectSpacing;
  /** Behind the text or in front of it, which doesn't make room for it. Not with `wrap`. */
  anchor?: DrawingAnchor | undefined;
  /** The field it is the result of, a key of Document.fields. */
  fieldId?: string | undefined;
  /** The content controls it is in, outer to inner, keys of Document.sdts. */
  sdtPath?: string[] | undefined;
}

export interface CellBorder {
  color: string;
  widthPx: number;
  style?: "single" | "double" | "dashed" | "dotted";
  /** Of a paragraph's border: the room between the line and the text, px. Default 1 pt above and below, 4 pt at the sides. */
  spacePx?: number;
}

export interface CellBorders {
  top?: CellBorder;
  right?: CellBorder;
  bottom?: CellBorder;
  left?: CellBorder;
}

/** The borders of a table, with those between its cells. */
export interface TableBorders extends CellBorders {
  insideH?: CellBorder;
  insideV?: CellBorder;
}

export interface CellMargin {
  top: number;
  right: number;
  bottom: number;
  left: number;
}

export interface TableCell {
  id: string;
  blocks: Block[];
  colSpan?: number;
  rowSpan?: number;
  /** Background fill (CSS color). */
  shading?: string;
  borders?: CellBorders;
  margin?: CellMargin;
  /** Preferred cell width (w:tcW); clamps content-derived min/max in autofit modes. */
  preferredWidth?: { px: number; type: "abs" | "pct" };
  /** No fill, though the table or its style has one. */
  shadingCleared?: boolean;
  /** Absent = "top". */
  vAlign?: "top" | "center" | "bottom";
  /** Absent = "lrTb". */
  textDirection?: "lrTb" | "tbRl" | "btLr" | "lrTbV" | "tbRlV" | "tbLrV";
  noWrap?: boolean;
  fitText?: boolean;
  hideMark?: boolean;
}

export interface RowProps {
  /** "atLeast" grows with the content, "exact" doesn't. */
  height?: { value: number; rule: "atLeast" | "exact" };
  /** Never split the row between two pages. */
  cantSplit?: boolean;
  /** Repeat the row at the top of every page the table goes on to. */
  repeatHeader?: boolean;
}

export interface TableRow {
  cells: TableCell[];
  props?: RowProps;
}

export interface TableCondOverrides {
  firstRow?: boolean;
  lastRow?: boolean;
  firstCol?: boolean;
  lastCol?: boolean;
  bandRows?: boolean;
  bandCols?: boolean;
}

export interface TableBlock {
  kind: "table";
  id: string;
  revision: number;
  rows: TableRow[];
  /** Column widths as fractions of content width (sum = 1). Absent = equal. In
   *  autofit modes this is the last-known snapshot / export grid hint. */
  colFractions?: number[];
  /** Column sizing strategy (w:tblLayout + w:tblW). Absent = "fixed". */
  widthMode?: "fixed" | "autofitContents" | "autofitWindow";
  /** Width of the whole table, in "fixed" mode. Absent = as wide as the text. */
  preferredWidth?: { type: "pct" | "px"; value: number };
  align?: "left" | "center" | "right";
  indentPx?: number;
  /** Columns from right to left. */
  bidiVisual?: boolean;
  overlap?: "never" | "overlap";
  /** For people who can't see the table: its title and what it shows. */
  caption?: string;
  description?: string;
  defaultBorders?: TableBorders;
  defaultShading?: string;
  defaultCellMargin?: CellMargin;
  /** Table-style reference (→ Document.tableStyles); effective cell formatting is baked. */
  styleId?: string | undefined;
  /** Which conditional bands of the referenced style are active (w:tblLook). */
  condOverrides?: TableCondOverrides;
  /** The field it is the result of, a key of Document.fields. */
  fieldId?: string | undefined;
  /** The content controls it is in, outer to inner, keys of Document.sdts. */
  sdtPath?: string[] | undefined;
}

// ── Math (MathML AST) — mirrors shared/src/model/math.ts ─────────────────────
export type MathVariant =
  | "normal" | "bold" | "italic" | "bold-italic" | "double-struck" | "fraktur"
  | "bold-fraktur" | "script" | "bold-script" | "sans-serif" | "bold-sans-serif"
  | "sans-serif-italic" | "sans-serif-bold-italic" | "monospace";

export interface MathRow { type: "row"; children: MathNode[]; }
export interface MathIdent { type: "ident"; text: string; variant?: MathVariant; }
export interface MathNumber { type: "number"; text: string; }
export interface MathOperator { type: "op"; text: string; stretchy?: boolean; form?: "prefix" | "infix" | "postfix"; }
export interface MathText { type: "text"; text: string; }
export interface MathSpace { type: "space"; widthEm?: number; }
export interface MathFrac { type: "frac"; num: MathNode; den: MathNode; bevelled?: boolean; thickness?: "0" | "normal"; }
export interface MathScript { type: "script"; base: MathNode; sub?: MathNode; sup?: MathNode; }
export interface MathRadical { type: "radical"; radicand: MathNode; index?: MathNode; }
export interface MathFenced { type: "fenced"; open: string; close: string; separators?: string; child: MathNode; }
export interface MathLimit { type: "limit"; base: MathNode; under?: MathNode; over?: MathNode; accent?: boolean; }
export interface MathNary { type: "nary"; op: string; sub?: MathNode; sup?: MathNode; body: MathNode; hideOp?: boolean; }
export interface MathMatrix { type: "matrix"; rows: MathNode[][]; colAlign?: ("left" | "center" | "right")[]; }
export interface MathPhantom { type: "phantom"; child: MathNode; }
export interface MathUnknown { type: "unknown"; omml?: string; mathml?: string; }
export type MathNode =
  | MathRow | MathIdent | MathNumber | MathOperator | MathText | MathSpace
  | MathFrac | MathScript | MathRadical | MathFenced | MathLimit | MathNary
  | MathMatrix | MathPhantom | MathUnknown;
export interface MathEquation { root: MathRow; display: boolean; }

/** A display (block) equation — Word's m:oMathPara. */
export interface EquationBlock {
  kind: "equation";
  id: string;
  revision: number;
  equation: MathEquation;
  align?: "left" | "center" | "right";
  /** Uniform size multiplier (drag-to-resize), default 1. Clamped to [0.25, 4].
   *  Round-trips to .docx as the equation paragraph's run font size. */
  scale?: number | undefined;
  /** Absent = no space over or under it. */
  spacing?: ObjectSpacing;
  fieldId?: string | undefined;
  sdtPath?: string[] | undefined;
}

/** An embedder-defined custom block, drawn on canvas by a registered block type
 *  (see `registerBlockType`). Atomic + non-editable; holds only JSON-serializable
 *  `data`. Has no native OOXML (export is lossy by default). */
export interface CustomBlock {
  kind: "custom";
  id: string;
  revision: number;
  customType: string;
  data: unknown;
  /** Only of a chart or diagram that is kept from a Word file. */
  spacing?: ObjectSpacing;
  fieldId?: string | undefined;
  sdtPath?: string[] | undefined;
}

export type Block = Paragraph | ImageBlock | TableBlock | EquationBlock | CustomBlock | ShapeBlock;

/** Conditional-format slots of a table style (OOXML w:tblStylePr types). */
export type TableCond =
  | "wholeTable"
  | "firstRow" | "lastRow" | "firstCol" | "lastCol"
  | "band1Horz" | "band2Horz" | "band1Vert" | "band2Vert"
  | "nwCell" | "neCell" | "swCell" | "seCell";

export interface TableCondProps {
  char?: Partial<CharStyle>;
  para?: Partial<ParaStyle>;
  shading?: string;
  borders?: CellBorders;
  margin?: CellMargin;
}

export interface TableStyle {
  id: string;
  name: string;
  basedOn?: string;
  conds: Partial<Record<TableCond, TableCondProps>>;
  rowBandSize?: number;
  colBandSize?: number;
}

export type BandContainer = "header" | "footer" | "headerFirst" | "headerEven" | "footerFirst" | "footerEven";

export interface SectionProps {
  pageWidthPx: number;
  pageHeightPx: number;
  marginPx: { top: number; right: number; bottom: number; left: number };
  /** Newspaper columns. Absent = single column. `sep` draws a line between them; `cols`
   *  gives each its own width. */
  columns?: { count: number; gapPx: number; sep?: boolean; cols?: { widthPx: number; spaceAfterPx: number }[] };
  /** How the document's last section begins. Absent = "nextPage". */
  breakType?: SectionBreakType;
  pageNumberStart?: number;
  /** How this section's page numbers look, also in the contents. A PAGE field with a
   *  format of its own keeps that. Absent = 1, 2, 3. */
  pageNumberFormat?: PageNumFmt;
  headerDistancePx?: number;
  footerDistancePx?: number;
  lineNumbering?: LineNumbering;
  /** Header/footer block stories. {page}/{pages} tokens in run text are
   *  substituted per page at layout time. */
  header?: Block[];
  footer?: Block[];
  headerFirst?: Block[];
  headerEven?: Block[];
  footerFirst?: Block[];
  footerEven?: Block[];
}

/** Line numbers in the margin (OOXML w:lnNumType). */
export interface LineNumbering {
  /** Show every Nth number. Default 1. */
  countBy?: number;
  /** The first line's number. Default 1. */
  start?: number;
  /** Default "newPage". */
  restart?: "continuous" | "newPage" | "newSection";
  /** Between the numbers and the text. */
  distancePx?: number;
}

/** How a section begins: on the next page, on the next even or odd one, or right below the
 *  section before it on the same page. */
export type SectionBreakType = "nextPage" | "evenPage" | "oddPage" | "continuous";

/** What a section changes from the document's page setup; `columns: null` is one column. */
export type SectionPatch = Partial<Omit<SectionProps, "columns" | "breakType">> & { columns?: NonNullable<SectionProps["columns"]> | null };

export type NamedStyleType = "paragraph" | "character";

export interface NamedStyle {
  /** Shares the docx styleId space ("Normal", "Heading1", …). */
  id: string;
  /** Display name. */
  name: string;
  /** Paragraph vs character style. Optional; untyped styles read as "paragraph". */
  type?: NamedStyleType;
  basedOn?: string;
  char: Partial<CharStyle>;
  para: Partial<ParaStyle>;
}

export interface Stylesheet {
  styles: NamedStyle[];
  defaultStyleId: string;
}

export type ListNumberFormat = "bullet" | "decimal" | "lowerLetter" | "upperLetter" | "lowerRoman" | "upperRoman";

export interface ListLevel {
  format: ListNumberFormat;
  /** Marker pattern; %N is level N-1's counter (e.g. "%1."). Ignored for bullets. */
  text: string;
  bulletChar?: string;
  indentLeftPx: number;
  /** How far before `indentLeftPx` the number starts. Negative: how far behind it. */
  hangingPx: number;
  start: number;
  markerStyle?: Partial<CharStyle>;
}

export interface ListDefinition {
  id: string;
  /** Up to 9 levels (0..8). */
  levels: ListLevel[];
}

export interface DocPosition {
  blockId: string;
  offset: number;
}

export interface DocSelection {
  anchor: DocPosition;
  focus: DocPosition;
  /** Preserved X column for Up/Down caret movement. */
  goalX?: number;
  /** "Select all": what has no letters is meant too, such as a picture above the first line. */
  all?: true;
}

export interface BookmarkRange {
  start: DocPosition;
  end: DocPosition;
  /** All of the paragraph `start` is in, whatever its text becomes. Both offsets are 0. */
  whole?: true;
  /** Where its ends were in text that is deleted, for when that is put back. Keep it as it is. */
  lost?: { start?: LostPlace[]; end?: LostPlace[] };
}

/** A place in text that is deleted: in which paragraph, how far into it or into the `cut`
 *  characters that were deleted, and checksums of a few characters around. */
export interface LostPlace {
  block: string;
  cut?: number;
  offset: number;
  near?: [before: number, sum: number, after: number, sum: number];
}

/** OOXML page-number / list format (the field `\* <fmt>` switch). */
export type PageNumFmt = "arabic" | "roman" | "Roman" | "alpha" | "Alpha";
/** IF-field comparison operators. */
export type IfOp = "=" | "<>" | "<" | ">" | "<=" | ">=";

/** Typed, parsed form of a BUILT-IN field's definition (drives the field UI + the
 *  evaluator). TOC keeps its own path and is not here. */
export type FieldSpec =
  | { type: "PAGE"; numFmt?: PageNumFmt }
  /** `ofSection`: those of its section only (SECTIONPAGES). */
  | { type: "NUMPAGES"; numFmt?: PageNumFmt; ofSection?: true }
  | { type: "DATE"; format: string }
  | { type: "TIME"; format: string }
  | { type: "IF"; operandA: string; op: IfOp; operandB: string; trueRuns: Run[]; falseRuns: Run[] }
  /** A cross-reference to a bookmark: REF shows the bookmarked text, PAGEREF its page. */
  | { type: "REF"; bookmark: string; show?: RefShow }
  | { type: "PAGEREF"; bookmark: string }
  /** The number of a caption: one more than the last with the same `label`. `resetLevel`
   *  starts again after each heading of that level, `start` at that number; `repeat`
   *  gives the last number again. */
  | { type: "SEQ"; label: string; numFmt?: PageNumFmt; resetLevel?: number; start?: number; repeat?: true }
  /** The last heading of a level before here: its text, with `number` only the digits of its
   *  number ("2" for "Chapter 2"), or what `show` says. In a header or footer the first one
   *  on the page, or with `last` the last, and the one before the page if it has none.
   *  With `level` 0 any paragraph or text in the style named `style`. */
  | { type: "STYLEREF"; level: number; style?: string; number?: true; show?: RefShow; last?: true }
  /** The number of the footnote or endnote whose reference the bookmark spans. */
  | { type: "NOTEREF"; bookmark: string; superscript?: true }
  /** What a letter says to each recipient: the column `name` of the list of recipients. */
  | { type: "MERGEFIELD"; name: string }
  /** What it says is worked out from `Document.sources`; its runs hold what it said last. */
  | { type: "CITATION"; items: CitationItem[]; lcid?: string };

/** What a REF shows of its target: the text (default), its list number ("number" as it
 *  stands, "fullNumber" with the numbers above it, "relativeNumber" with those that differ
 *  from here), or whether it is above or below. */
export type RefShow = "number" | "fullNumber" | "relativeNumber" | "position";

/** A generic OOXML field tracked in the model (custom host-resolved + built-in).
 *  Its result is the blocks/runs carrying its `id` as `fieldId`. */
export interface FieldDef {
  id: string;
  /** Verbatim w:instrText, re-emitted on export. */
  instruction: string;
  /** Field keyword, uppercased (the first instruction token). */
  name: string;
  kind: "builtin" | "custom";
  /** Parsed spec for built-ins the editor understands; absent for opaque fields. */
  spec?: FieldSpec;
}

export type SdtType = "richText" | "plainText" | "checkbox" | "dropDown" | "comboBox" | "date";

export interface SdtProps {
  type: SdtType;
  alias?: string;
  tag?: string;
  placeholder?: boolean;
  /** What the placeholder said, to show again when what replaced it is deleted. */
  prompt?: string;
  /** The control goes away once its content is edited, as in templates (w:temporary): what is
   *  typed over its placeholder is ordinary text. */
  temporary?: boolean;
  listItems?: { display: string; value: string }[];
  dateFormat?: string;
  checked?: boolean;
  lockContent?: boolean;
  lockControl?: boolean;
}

/** Text behind the text of every page. */
export interface TextWatermark {
  kind: "text";
  text: string;
  fontFamily: string;
  color: string;
  bold?: boolean;
  italic?: boolean;
  /** Absent = as large as fits between the margins. */
  fontSizePx?: number;
  /** Rising from the bottom left to the top right. */
  diagonal?: boolean;
  semitransparent?: boolean;
  /** The box the text is stretched over, when a Word file gives it an unusual one. */
  widthPx?: number;
  heightPx?: number;
  /** Not on pages that have a first-page header. */
  notOnFirst?: boolean;
}

/** A picture behind the text of every page. */
export interface PictureWatermark {
  kind: "picture";
  src: string;
  mediaId?: string;
  widthPx: number;
  heightPx: number;
  /** Pale, so that the text on it can be read. */
  washout?: boolean;
  notOnFirst?: boolean;
}

export type Watermark = TextWatermark | PictureWatermark;

export interface Document {
  section: SectionProps;
  blocks: Block[];
  watermark?: Watermark;
  stylesheet?: Stylesheet;
  /** List definitions keyed by id. */
  lists?: Record<string, ListDefinition>;
  /** Table styles keyed by id (docx styleId space). */
  tableStyles?: Record<string, TableStyle>;
  /** Footnote bodies keyed by ref id. */
  footnotes?: Record<string, Paragraph[]>;
  /** Endnote bodies keyed by ref id. */
  endnotes?: Record<string, Paragraph[]>;
  /** Fields keyed by id; the runs and blocks of their results have it as `fieldId`. */
  fields?: Record<string, FieldDef>;
  /** Distance of the tab stops after a paragraph's own, px. Absent = 48. */
  defaultTabStopPx?: number;
  /** Add the space after a paragraph to the space before the next (Word's "Don't use HTML paragraph auto spacing"). Absent = the larger of the two. */
  sumParagraphSpacing?: boolean;
  /** Content-control properties keyed by sdt id (runs/blocks carry membership via sdtPath). */
  sdts?: Record<string, SdtProps>;
  /** Bookmark name → character range. */
  bookmarks?: Record<string, BookmarkRange>;
  /** The document's `TOC` field instruction (e.g. ` TOC \o "1-3" \h `), captured
   *  on import. Absent when the document has no TOC field. */
  tocInstruction?: string;
  /** Block id of the paragraph holding the (empty/placeholder) `TOC` field, captured
   *  on import so a headless render can build the entries at the right spot. */
  tocAnchorBlockId?: string;
  /** How many words the document should get, shown next to its word count. */
  wordGoal?: number;
  /** Further lists besides the table of contents, such as a list of figures. */
  tocs?: Record<string, { instruction: string }>;
  /** What the document can cite, by tag. */
  sources?: Record<string, Source>;
  /** The style of its citations and lists of sources. */
  citationSettings?: CitationSettings;
}

export interface CitationSettings {
  style: CitationStyleId;
  /** How a numbered style numbers. Absent = as the sources are cited. */
  order?: CitationOrder;
  /** Pages in ДСТУ are "с. 12", although Word marked the text as English. */
  language?: "uk";
  /** What a Word file said, written back until another style is chosen. */
  word?: { selectedStyle: string; styleName?: string; version?: string };
}
