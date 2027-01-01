// .docx import — shared types.
//
// The pipeline is: zip → XML parts → IR (intermediate representation) → model.
// The IR is a faithful-but-minimal decode of document.xml: the parser keeps
// everything it understands (even what the model can't hold yet); mapToModel
// decides what survives and emits an ImportWarning for every lossy decision.

import type { Carried, SdtProps, ShapeTextBody } from "@cw/shared";
import type { Document, FieldDef, MathRow, PageNumFmt, ShapeFill, ShapePath, ReviewLayer } from "@cw/shared";

export type ImportPhase = "unzip" | "styles" | "parse" | "map";

export type ImportErrorCode = "NOT_ZIP" | "ENCRYPTED" | "NO_DOCUMENT_PART" | "MALFORMED_XML" | "TOO_LARGE";

export class ImportError extends Error {
  readonly code: ImportErrorCode;
  constructor(code: ImportErrorCode, message: string) {
    super(message);
    this.name = "ImportError";
    this.code = code;
  }
}

export interface ImportWarning {
  code: string;
  message: string;
  /** With "changes-accepted", which is there when tracked changes were asked for and some couldn't be
   *  kept: how many were accepted, and where. */
  count?: number;
  places?: { place: string; count: number }[];
}

/** Deduplicating warning collector — a 70-page doc with 400 tabs should say
 *  "tabs converted" once, not 400 times. */
export class WarningSink {
  readonly list: ImportWarning[] = [];
  private readonly seen = new Set<string>();
  add(code: string, message: string): void {
    if (this.seen.has(code)) return;
    this.seen.add(code);
    this.list.push({ code, message });
  }
}

export interface ImportResult {
  doc: Document;
  /** Every lossy mapping decision — surfaced, not swallowed. */
  warnings: ImportWarning[];
  /** blob: URLs created for embedded media; caller revokes when the doc is discarded. */
  mediaUrls: string[];
  /** Raw embedded image bytes, populated only when runImport is called with
   *  { collectMediaBytes: true } — the Node/backend path, which content-addresses
   *  them into its own media store instead of minting blob: URLs. Each `src`
   *  matches the ImageBlock.src the mapper assigned, so the caller can swap in a
   *  mediaId. Empty (and mediaUrls carry blob: URLs) in the browser path. */
  media: ImportMedia[];
  /** Tracked changes and comments, if they were asked for. */
  review?: ReviewLayer;
}

/** A collected embedded image (Node/backend path). */
export interface ImportMedia {
  /** The synthetic src the mapper put on the ImageBlock (e.g. "cw-media:0"). */
  src: string;
  bytes: Uint8Array;
  mime: string;
}

/** Sink the media store routes raw image bytes to instead of creating a blob:
 *  URL. Returns the src string to stamp on the ImageBlock. */
export interface MediaCollector {
  add(bytes: Uint8Array, mime: string): string;
}

export interface RunImportOpts {
  onProgress?: (phase: ImportPhase, pct: number) => void;
  /** Collect raw image bytes (and skip blob: URL creation) for Node/backend
   *  callers that content-address media themselves. */
  collectMediaBytes?: boolean;
  /** Change the main document part, a header or footer, or the notes before they are read. For
   *  adapters that handle markup the importer knows nothing about. */
  rewrite?: (part: string, xml: string) => string;
  /** Refuse files that need more than this, with the code TOO_LARGE. */
  limits?: ImportLimits;
}

export interface ImportLimits {
  /** Bytes that may be unpacked. */
  unpacked?: number;
  /** Bytes of JavaScript's heap that reading the XML may take, by a careful guess. */
  heap?: number;
}

// ---------------------------------------------------------------------------
// Worker protocol

export interface ToWorker {
  id: number;
  buf: ArrayBuffer; // transferred, not cloned
  /** Keep tracked changes and comments: see ReviewedImportOpts. */
  tracked?: boolean;
}

export type FromWorker =
  | { id: number; type: "progress"; phase: ImportPhase; pct: number }
  | { id: number; type: "done"; result: ImportResult }
  | { id: number; type: "error"; code: ImportErrorCode; message: string };

// ---------------------------------------------------------------------------
// IR — what documentParser produces. Units stay as OOXML units (twips,
// half-points); conversion to px happens in mapToModel via units.ts.

/** Direct run formatting decoded from w:rPr. Absent field = "inherit" —
 *  resolved through the style cascade in milestone 2, from defaults today. */
export interface IRRunProps {
  /** w:rStyle reference — recorded now, resolved when StyleResolver lands. */
  styleId?: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  /** Raw w:u/@w:val ("single", "double", "dotted", "dash", "wave", …) when the
   *  underline is on and not a plain single line. */
  underlineStyle?: string;
  /** Raw w:u/@w:color: hex without '#' ("FF0000") or "auto". */
  underlineColor?: string;
  /** w:u/@w:themeColor — theme color slot for the underline ("accent1", …). */
  underlineColorTheme?: string;
  strikethrough?: boolean;
  /** Raw w:color value: hex without '#' ("FF0000") or "auto". */
  color?: string;
  /** w:sz — half-points. */
  sizeHalfPoints?: number;
  /** w:spacing w:val — character tracking (inter-glyph spacing) in twips
   *  (twentieths of a point); negative = condensed. Maps to letterSpacingPx. */
  letterSpacingTwips?: number;
  /** w:rFonts w:ascii. */
  fontAscii?: string;
  /** The whole w:rFonts element, where it refers to a theme font. */
  themeFonts?: string;
  /** The theme that it was read with, see fontSchemeId. */
  themeId?: string;
  /** w:rFonts w:asciiTheme — theme font slot ("minorHAnsi", "majorHAnsi", …). */
  fontThemeAscii?: string;
  /** w:rFonts w:hAnsi / w:hAnsiTheme — high-ANSI (Latin) slot. Falls back to the
   *  ascii slot for the model's single Latin `fontFamily`. */
  fontHAnsi?: string;
  fontThemeHAnsi?: string;
  /** w:rFonts w:cs / w:cstheme — complex-script slot (→ fontFamilyComplexScript). */
  fontCs?: string;
  fontThemeCs?: string;
  /** w:rFonts w:eastAsia / w:eastAsiaTheme — East-Asian (CJK) slot (→ fontFamilyEastAsia). */
  fontEastAsia?: string;
  fontThemeEastAsia?: string;
  /** The run names its Latin font for East Asian text as well, where its styles name another. */
  ownEastAsia?: boolean;
  /** w:color w:themeColor — theme color slot ("accent1", "text1", …). */
  colorTheme?: string;
  /** w:color w:themeTint — hex byte ("00".."FF"); lightens the theme color toward white. */
  colorThemeTint?: string;
  /** w:color w:themeShade — hex byte ("00".."FF"); darkens the theme color toward black. */
  colorThemeShade?: string;
  /** w:highlight w:val — named highlight color ("yellow", "green", …), tri-state
   *  (issue #155): a color name, `null` for an explicit `w:val="none"` (clears a
   *  highlight inherited from a character style), or absent (inherit). The `null`
   *  flows through mergeRun/mergeProps to override an inherited color. */
  /** w:shd of the text, where it has no highlight. */
  shading?: string | null;
  highlight?: string | null;
  /** w:vertAlign w:val — "superscript" | "subscript" | "baseline". */
  vertAlign?: string;
  /** w:vanish — hidden text (Word shows it only with ¶ marks on). */
  vanish?: boolean;
  /** w:caps — all-caps display toggle. */
  caps?: boolean;
  /** w:smallCaps — small-capitals display toggle. */
  smallCaps?: boolean;
  /** w:rtl — explicit right-to-left run direction. */
  rtl?: boolean;
  /** w:dstrike — double strikethrough. */
  doubleStrikethrough?: boolean;
  /** w:position/@w:val — signed baseline raise/lower in half-points (+ raises). */
  positionHalfPoints?: number;
  /** w:kern/@w:val — kerning min font size in half-points. */
  kerningHalfPoints?: number;
  /** w:w/@w:val — character width scaling as a percentage (1..600). */
  widthScalePct?: number;
  /** w:em/@w:val — emphasis-mark style ("dot", "comma", "circle", "underDot", "none"). */
  emphasisMark?: string;
  /** w:outline — outlined text effect. */
  outline?: boolean;
  /** w:shadow — drop-shadow text effect. */
  shadow?: boolean;
  /** w:emboss — embossed text effect. */
  emboss?: boolean;
  /** w:imprint — imprinted/engraved text effect. */
  imprint?: boolean;
  /** w:snapToGrid — snap glyph advances to the document grid (Word default ON; explicit "0" = off). */
  snapToGrid?: boolean;
  /** w:noProof — left out of spelling and grammar checks. */
  noProof?: boolean;
  /** w:lang — proofing language (@w:val/@w:eastAsia/@w:bidi); at least one attr present. */
  lang?: { val?: string; eastAsia?: string; bidi?: string };
  /** w:bdr — raw run border (mapped to a CellBorder in mapToModel). */
  runBorder?: IRRawBorder;
  /** w:fitText/@w:val — fit-text target width in twips. */
  fitTextTwips?: number;
  /** w:sym — a symbol-font glyph: the font name + the hex code point Word stores.
   *  mapToModel sets CharStyle.symbol (+ fontFamily) and the run text to the glyph. */
  symbol?: { font: string; char: string };
  /** Hyperlink membership (set on runs inside a w:hyperlink). Resolved to a URL
   *  in mapToModel: relId via the part's rels (external target), or anchor for
   *  an in-document bookmark (kept as "#name"). */
  linkRelId?: string;
  linkAnchor?: string;
  /** The address of a link that is a field, which has it in its instruction. */
  linkUrl?: string;
  /** w:footnoteReference w:id — this run is a footnote marker. mapToModel sets
   *  the run text to the sequential note number and CharStyle.footnoteRef. */
  footnoteId?: string;
  /** w:endnoteReference w:id — this run is an endnote marker. mapToModel sets
   *  the run text to the sequential note number and CharStyle.endnoteRef. */
  endnoteId?: string;
  /** This run is the note's own mark (w:customMarkFollows), and not its number. */
  noteMark?: boolean;
}

/** w:sdtPr — content-control properties, decoded faithfully (mapToModel turns
 *  these into the model's SdtProps; runs inside the control carry the sdtPath). */
export interface IRSdtProps {
  /** What the model doesn't know (see carry.ts). */
  carried?: Carried;
  type: "richText" | "plainText" | "checkbox" | "dropDown" | "comboBox" | "date";
  object?: SdtProps["object"];
  alias?: string;
  tag?: string;
  /** w:showingPlcHdr — the content is currently the gray placeholder. */
  placeholder?: boolean;
  /** w:temporary: the control goes away once its content is edited. */
  temporary?: boolean;
  listItems?: { display: string; value: string }[];
  dateFormat?: string;
  checked?: boolean;
  /** w14:checkedState / w14:uncheckedState — the checked/unchecked glyph (font +
   *  UPPER-CASE hex code point). Preserved so the checkbox round-trips its marks. */
  checkedSymbol?: { font: string; val: string };
  uncheckedSymbol?: { font: string; val: string };
  lockContent?: boolean;
  lockControl?: boolean;
}

/** What the warning `embedded-skipped` says. */
export const EMBEDDED_SKIPPED =
  "An object of another program, such as a formula of MathType, could not be kept, because of where it stands, or because a part of it is missing or too large. Where a picture can stand, its picture is there instead.";

export type IRInline =
  | { kind: "run"; text: string; props: IRRunProps; sdtPath?: string[]; fieldId?: string }
  /** Inline equation (w:p-level m:oMath) — becomes a single-U+FFFC run carrying
   *  the MathML on CharStyle.equation. `props` carries run-like metadata the
   *  w:hyperlink backfill tags on (linkRelId/linkAnchor) so a linked equation
   *  keeps its hyperlink. */
  | {
      kind: "mathInline"; root: MathRow; props?: IRRunProps; sdtPath?: string[]; fieldId?: string;
      /** An object of another program (w:object); `root` says what it is. `picture`: what is left
       *  of it if it can't be kept. `led`: an address that led out of the document was removed. */
      object?: { xml: string; led?: boolean; widthEmu: number; heightEmu: number; raiseHalfPoints?: number; picture?: IRInline };
    }
  /** m:oMathPara, one root for each m:oMath: an EquationBlock where it has a line of its own,
   *  and inline where it hasn't (see `apart` in mapToModel). */
  | {
      kind: "mathPara";
      roots: MathRow[];
      /** m:oMathParaPr/m:jc. */
      align?: "left" | "center" | "right";
      props?: IRRunProps;
      sdtPath?: string[];
      fieldId?: string;
    }
  /** page=true for w:br w:type="page" (→ pageBreakBefore on the follower);
   *  column=true for w:br w:type="column" (→ columnBreakBefore). A line break is "\v" in
   *  the text of its run. */
  | { kind: "break"; page?: boolean; column?: boolean; fieldId?: string }
  /** A drawing that is only carried: a chart, SmartArt. */
  | { kind: "object"; label: string; xml: string; alt?: string; widthEmu: number; heightEmu: number; props?: IRRunProps; effectEmu?: { above: number; below: number }; fieldId?: string }
  /** w:drawing / w:pict — becomes a block-level ImageBlock (model has no inline images). */
  | {
      kind: "image";
      /** Of its run, which sets the height of its line. */
      props?: IRRunProps;
      /** wp:effectExtent of what is in line with the text. */
      effectEmu?: { above: number; below: number };
      fieldId?: string;
      relId: string;
      /** wp:docPr @descr — alternative text. */
      alt?: string;
      widthEmu?: number;
      heightEmu?: number;
      /** a:srcRect crop insets, each a 0..1 fraction of the source trimmed off that
       *  edge (OOXML stores 1/1000 of a percent; the parser normalizes to a fraction). */
      crop?: { left: number; top: number; right: number; bottom: number };
      /** pic spPr a:xfrm@rot in degrees (OOXML stores 60000ths) → ImageBlock.rotation. */
      rotationDeg?: number;
      anchored: boolean;
      /** For wp:anchor: square = text wraps around (maps to ImageBlock.wrap);
       *  block = wrap mode the model can't express (none/topAndBottom). */
      anchorWrap?: "square" | "block";
      /** wp:positionH/wp:align when present. */
      anchorAlign?: "left" | "right" | "center";
      /** The wp:anchor itself (see `keepAnchor`). */
      anchorXml?: string;
      /** wp14:anchorId / wp14:editId on the wp:inline|wp:anchor container — Word's
       *  persistent drawing ids, preserved verbatim → ImageBlock.drawingId. */
      anchorId?: string;
      editId?: string;
      /** Set for wrapNone anchors (image sits behind/in-front of text, not in
       *  the flow). Maps to ImageBlock.anchor — positioned absolutely, no flow
       *  height, no text reflow. */
      anchorFloat?: {
        behind: boolean;
        offsetXEmu: number;
        offsetYEmu: number;
        relFromH: "page" | "margin" | "column" | "leftMargin" | "rightMargin" | "character";
        relFromV: "page" | "margin" | "paragraph" | "line" | "topMargin" | "bottomMargin";
        decorative?: boolean;
        /** wp:anchor @relativeHeight — stacking order within the layer. */
        z?: number;
      };
    }
  /** w:drawing → …/wordprocessingShape → wps:wsp — a DrawingML preset shape. Becomes
   *  a block-level ShapeBlock (mapShape). Recognized presets map through; unknown
   *  presets are still parsed (mapShape maps them to rect + warns). */
  | {
      kind: "shape";
      /** Of its run, which sets the height of its line. */
      props?: IRRunProps;
      /** wp:effectExtent of what is in line with the text. */
      effectEmu?: { above: number; below: number };
      fieldId?: string;
      /** wp:docPr @descr — alternative text. */
      alt?: string;
      /** a:prstGeom@prst — the raw preset name (rect/ellipse/roundRect/…). Falls
       *  back to "rect" when the shape carries a custom geometry (a:custGeom) with
       *  no preset. */
      preset: string;
      /** a:avLst → a:gd (name → the numeric value of its `val N` formula). */
      adjust?: Record<string, number>;
      /** a:custGeom → a:pathLst/a:path parsed into a normalized (0–1) path — maps to
       *  ShapeBlock.geometry.custom (PR 7, issue #220). Absent = a preset geometry. */
      custom?: ShapePath;
      widthEmu?: number;
      heightEmu?: number;
      /** a:xfrm@rot in degrees (OOXML stores 60000ths of a degree). */
      rotationDeg?: number;
      /** spPr's direct a:solidFill (color) / a:noFill (none); absent = default. */
      fill?: ShapeFill;
      /** a:ln: a solid stroke (color + point width, optional a:prstDash) or an
       *  explicit no-outline. */
      stroke?: { color: string; widthPt: number; dash?: string } | { none: true };
      /** wps:txbx → w:txbxContent block flow (the text box body) — mapped to
       *  ShapeBlock.text (paragraphs only; PR 3). Absent = no text box. */
      text?: IRBlock[];
      /** Margins and vertical place of the text box. */
      body?: Pick<ShapeTextBody, "insetsPx" | "anchor">;
      /** wpg:wgp group container — the member drawings in their child coordinate
       *  space. Maps to ShapeBlock.group (mapShape). Absent = a leaf shape. */
      group?: IRShapeGroup;
      /** True when the shape lives in a wp:anchor (out-of-flow), false for wp:inline. */
      anchored?: boolean;
      /** For wp:anchor: square = text wraps around (maps to ShapeBlock.wrap); block =
       *  a wrap mode the model can't express (none/topAndBottom). Mirrors the image. */
      anchorWrap?: "square" | "block";
      /** wp:positionH/wp:align when present. */
      anchorAlign?: "left" | "right" | "center";
      /** The wp:anchor itself (see `keepAnchor`). */
      anchorXml?: string;
      /** Set for wrapNone anchors (shape sits behind/in-front of text). Maps to
       *  ShapeBlock.anchor — positioned absolutely, no flow height, no text reflow. */
      anchorFloat?: {
        behind: boolean;
        offsetXEmu: number;
        offsetYEmu: number;
        relFromH: "page" | "margin" | "column" | "leftMargin" | "rightMargin" | "character";
        relFromV: "page" | "margin" | "paragraph" | "line" | "topMargin" | "bottomMargin";
        decorative?: boolean;
        /** wp:anchor @relativeHeight — stacking order within the layer. */
        z?: number;
      };
      /** wp14:anchorId / wp14:editId on the wp:inline|wp:anchor container — preserved verbatim. */
      anchorId?: string;
      editId?: string;
    };

/** wpg:wgp / wpg:grpSp group container in the IR — the group's child coordinate
 *  space (a:chOff/a:chExt, EMU) and its member drawings. Maps to ShapeBlock.group. */
export interface IRShapeGroup {
  childOffXEmu: number;
  childOffYEmu: number;
  childExtXEmu: number;
  childExtYEmu: number;
  children: IRShapeChild[];
}

/** One member of an {@link IRShapeGroup}: a shape at its local rect (a:xfrm
 *  a:off/a:ext in the child coordinate space), which may itself be a nested group. */
export interface IRShapeChild {
  /** a:off x/y in the child coordinate space (EMU). */
  xEmu: number;
  yEmu: number;
  preset: string;
  adjust?: Record<string, number>;
  /** a:custGeom freeform path (normalized) when this member is a custom shape. */
  custom?: ShapePath;
  /** a:ext cx/cy in the child coordinate space (EMU). */
  widthEmu: number;
  heightEmu: number;
  rotationDeg?: number;
  fill?: ShapeFill;
  stroke?: { color: string; widthPt: number; dash?: string } | { none: true };
  text?: IRBlock[];
  /** Margins and vertical place of the text box. */
  body?: Pick<ShapeTextBody, "insetsPx" | "anchor">;
  /** Set when this member is itself a nested group. */
  group?: IRShapeGroup;
}

export interface IRParaProps {
  /** w:pStyle reference — recorded now, resolved when StyleResolver lands. */
  styleId?: string;
  align?: "left" | "center" | "right" | "justify";
  spaceBeforeTwips?: number;
  spaceAfterTwips?: number;
  /** w:spacing/@w:beforeAutospacing / @w:afterAutospacing (issue #160) — Word's
   *  "automatic" paragraph spacing (the HTML-<p> behavior); when set, Word ignores
   *  the explicit w:before/@w:after and computes the spacing itself. */
  spaceBeforeAuto?: boolean;
  spaceAfterAuto?: boolean;
  /** Multiplier — only set when lineRule is "auto" (or absent). */
  lineHeight?: number;
  /** w:lineRule. "auto" pairs with `lineHeight` (a 240ths multiplier);
   *  "exact"/"atLeast" pair with `lineExactTwips` (w:line as a twips height). An
   *  explicit "auto" is kept (not just left absent) so it OVERRIDES an inherited
   *  fixed rule through the strip-undefined style cascade (mergeProps). */
  lineRule?: "auto" | "exact" | "atLeast";
  /** Fixed line spacing in twips (w:line under lineRule exact/atLeast). */
  lineExactTwips?: number;
  indentLeftTwips?: number;
  /** w:ind/@w:right|@w:end — right-edge indent. */
  indentRightTwips?: number;
  /** Negative = hanging indent (w:hanging). */
  indentFirstLineTwips?: number;
  /** w:keepNext — maps onto ParaStyle.keepWithNext. */
  keepWithNext?: boolean;
  /** w:keepLines — maps onto ParaStyle.keepLinesTogether. */
  keepLinesTogether?: boolean;
  /** w:contextualSpacing — maps onto ParaStyle.contextualSpacing. */
  contextualSpacing?: boolean;
  /** w:pPr/w:tabs — raw tab stops (pos in twips; val/leader raw OOXML names). */
  tabStops?: { posTwips: number; val?: string; leader?: string }[];
  /** w:pageBreakBefore — this paragraph starts a new page. */
  pageBreakBefore?: boolean;
  /** w:outlineLvl — 0-8. Heading styles set it; drives TOC `\u`/heading detection. */
  outlineLevel?: number;
  /** w:numPr — list membership. numId "0" / null = explicitly NOT a list
   *  (overrides an inherited list from the paragraph style). */
  list?: { numId: string; level: number } | null;
  /** w:pPr/w:sectPr — this paragraph ENDS a section, which itself started on a new page
   *  ("page": nextPage/odd/even) or didn't. */
  sectionBreak?: "page" | "continuous";
  /** How the ending section itself starts (w:sectPr/w:type) —
   *  "evenPage"/"oddPage" force its first page onto an even/odd page number.
   *  Absent (or "nextPage") = a plain next-page break. */
  sectionBreakType?: "nextPage" | "evenPage" | "oddPage";
  /** The ending section's w:sectPr/w:lnNumType (line numbering), raw OOXML units. */
  sectionLineNumbering?: IRLineNumbering;
  /** The ending section's page size (twips), when its w:sectPr declares pgSz. */
  sectionPgSize?: { w: number; h: number };
  /** What the model doesn't know of the ending section (see carry.ts). */
  sectionCarried?: Carried;
  /** The ending section's margins (twips). */
  sectionMarginTwips?: { top: number; right: number; bottom: number; left: number };
  /** The ending section's newspaper columns (count > 1). */
  sectionColumns?: { count: number; spaceTwips?: number; sep?: boolean; cols?: { wTwips: number; spaceTwips: number }[] };
  /** The ending section's w:pgNumType w:start (page-number restart). */
  sectionPageNumberStart?: number;
  sectionPageNumberFormat?: PageNumFmt;
  /** The ending section's w:pgMar header/footer band distances (twips). */
  sectionHeaderDistTwips?: number;
  sectionFooterDistTwips?: number;
  /** The ending section's w:pgBorders (raw, mapped downstream). */
  sectionPgBorders?: IRPageBorders;
  /** The ending section's sectPr declares its own header/footer references —
   *  when such a section is flowed (not page-broken) its bands aren't applied. */
  sectionHasBands?: boolean;
  /** The ending section's header/footer references and w:titlePg. */
  sectionBands?: SectionBands;
  /** w:pPr/w:rPr — the paragraph MARK's run formatting. Word styles empty
   *  paragraphs (and the ¶ itself) with this; we use it for empty-run style. */
  markRunProps?: IRRunProps;
  /** w:bidi — paragraph base direction is RTL. */
  direction?: "ltr" | "rtl";
  /** w:pPr/w:pBdr — paragraph border edges (raw, mapped downstream). */
  borders?: IRParaBorders;
  /** A w:pBdr element is present — even if it declares no drawable edge (empty or
   *  all-nil), the paragraph EXPLICITLY declares its borders ("no box"), which
   *  clears a border box an inherited paragraph style provides (issue #153).
   *  Mirrors IRTableCell/IRTable.bordersSpecified. Flows through mergeProps so a
   *  direct clear overrides the style; distinguished from an absent w:pBdr. */
  bordersSpecified?: boolean;
  /** w:pPr/w:shd → paragraph-level shading, tri-state (issue #147):
   *  a CSS fill string when the element carries a real fill, `null` when the
   *  element is PRESENT but empty (`<w:shd w:val="clear" w:fill="auto"/>` /
   *  `w:val="nil"` — Word's "Shading → No Color": an explicit override that
   *  CLEARS shading inherited from a named style), and absent when there's no
   *  w:shd at all (inherit from the cascade). The `null` flows through
   *  `mergeProps` (which copies non-`undefined` values) and so overrides an
   *  inherited fill, unlike an absent prop. */
  shd?: string | null;
  /** w:widowControl — widow/orphan control (Word default ON; explicit "0" = off). */
  widowControl?: boolean;
  /** w:suppressLineNumbers — exclude this paragraph from line numbering. */
  suppressLineNumbers?: boolean;
  /** w:textAlignment — vertical line alignment (top/center/bottom/baseline). */
  textAlignment?: "top" | "center" | "bottom" | "baseline";
  /** w:mirrorIndents — symmetric indents under mirrored section margins. */
  mirrorIndents?: boolean;
  /** w:adjustRightInd — auto-adjust the right indent to the document grid. */
  adjustRightInd?: boolean;
  /** w:snapToGrid — snap glyphs to the document grid (Word default ON; explicit "0" = off). */
  snapToGrid?: boolean;
  /** w:suppressAutoHyphens — disable automatic hyphenation. */
  suppressAutoHyphens?: boolean;
  /** w:kinsoku — East-Asian line-break (kinsoku shori) on/off toggle (Word default ON). */
  kinsoku?: boolean;
  /** w:overflowPunct — allow punctuation to hang past the margin (Word default ON). */
  overflowPunct?: boolean;
  /** w:wordWrap — allow mid-word Latin breaks (Word default ON; explicit "0" = break anywhere). */
  wordWrap?: boolean;
  /** w:topLinePunct — compress punctuation at line start (East-Asian). */
  topLinePunct?: boolean;
  /** w:autoSpaceDE — auto-space between East-Asian and Latin text (Word default ON). */
  autoSpaceDE?: boolean;
  /** w:autoSpaceDN — auto-space between East-Asian text and numbers (Word default ON). */
  autoSpaceDN?: boolean;
}

/** Raw paragraph border edges (w:pBdr children). Mirrors IRBorders but carries
 *  the inter-paragraph `between` edge instead of the table inside edges. */
export interface IRParaBorders {
  top?: IRRawBorder;
  left?: IRRawBorder;
  bottom?: IRRawBorder;
  right?: IRRawBorder;
  between?: IRRawBorder;
}

/** A w:bookmarkStart / w:bookmarkEnd seen while walking a paragraph: its w:id
 *  (pairs start↔end, possibly across paragraphs), w:name (start only), and the
 *  UTF-16 offset within the paragraph text where it sits. */
export interface BookmarkMarker {
  id: string;
  name?: string;
  kind: "start" | "end";
  offset: number;
  /** Count of paragraph inlines emitted BEFORE this marker (its position in XML
   *  order). Lets mapToModel shift the offset past only the zero-width inlines
   *  (footnote/endnote references, inline equations) that genuinely precede the
   *  marker — a distinction the offset alone can't make, since a marker sitting
   *  just before such a 0-width inline shares its offset with one sitting just
   *  after. Block-level markers (start of the next paragraph) are 0. */
  inlineIndex?: number;
}

export interface IRParagraph {
  /** What the model doesn't know (see carry.ts). */
  carried?: Carried;
  kind: "paragraph";
  props: IRParaProps;
  inlines: IRInline[];
  /** w:bookmarkStart names anchored in this paragraph (TOC/cross-ref heuristics). */
  bookmarks?: string[];
  /** Start/end markers with offsets — resolved to model ranges in mapToModel. */
  bookmarkMarkers?: BookmarkMarker[];
  /** It is in the result of this field and has nothing in it that says so itself. */
  fieldId?: string;
  /** Block-level content-control ancestry (outer→inner) — mapped onto Block.sdtPath. */
  sdtPath?: string[];
  /** Set when this paragraph is in the result of a `TOC` field: the same object for each
   *  paragraph of one field, with its verbatim instrText. Lets a headless render anchor a
   *  freshly-built TOC at this exact block (mapToModel records the resulting block ids),
   *  instead of fragile ordinal counting. */
  tocField?: { instruction: string };
  /** w14:paraId / w14:textId — Word's persistent paragraph ids, preserved verbatim.
   *  mapToModel puts them on the FIRST model block this paragraph produces. */
  paraId?: string;
  textId?: string;
}

/** One raw border edge (w:top/w:left/… inside w:tblBorders or w:tcBorders).
 *  Kept raw (OOXML units) until mapToModel collapses the cascade to px. */
export interface IRRawBorder {
  /** w:val — "single", "double", "dashed", "nil"/"none", … */
  val: string;
  /** w:sz — eighths of a point. */
  sizeEighthPt?: number;
  /** w:color — hex without '#', or "auto". */
  color?: string;
  /** w:space — points between a paragraph's border and its text. */
  spacePt?: number;
}

export interface IRBorders {
  top?: IRRawBorder;
  left?: IRRawBorder;
  bottom?: IRRawBorder;
  right?: IRRawBorder;
  /** Interior horizontal/vertical edges (w:tblBorders only). */
  insideH?: IRRawBorder;
  insideV?: IRRawBorder;
}

/** Cell margins in twips, per side. Any side may be absent (inherits the next
 *  level of the cascade: cell → table → Word default). w:tcMar / w:tblCellMar. */
export interface IRCellMargin {
  top?: number;
  right?: number;
  bottom?: number;
  left?: number;
}

export interface IRTableCell {
  /** Full block content: paragraphs, images (inside paragraphs), nested tables. */
  blocks: IRBlock[];
  /** w:gridSpan — columns this cell covers (1 = normal). Maps to TableCell.colSpan. */
  gridSpan: number;
  /** w:vMerge — it begins a merged cell, or continues the one above. */
  vMerge?: "restart" | "continue";
  /** w:tcPr/w:tcBorders. */
  borders?: IRBorders;
  /** A w:tcBorders element is present — even if empty (all edges nil/absent), the
   *  author explicitly chose this cell's borders, so it must NOT fall back to the
   *  renderer's default grid. */
  bordersSpecified?: boolean;
  /** w:tcPr/w:shd → cell shading, tri-state like the paragraph path (issue #150):
   *  a CSS fill string, `null` for a present-but-empty w:shd (explicit "No Color"
   *  clear of a fill inherited from the table or table style), and absent when
   *  there's no w:shd (inherit through the cell → table → table-style cascade). */
  shd?: string | null;
  /** w:tcPr/w:tcMar — per-side inner padding override (twips). */
  marginTwips?: IRCellMargin;
  /** w:tcPr/w:tcW — preferred cell width. `abs` carries twips (dxa); `pct` carries
   *  a 0..1 fraction of the table width (w:w is fiftieths of a percent). Consulted
   *  only in autofit modes (→ TableCell.preferredWidth). */
  preferredWidth?: { type: "abs"; twips: number } | { type: "pct"; frac: number };
  /** w:tcPr/w:vAlign — vertical alignment of cell content (→ TableCell.vAlign).
   *  Absent (or "top") = top-aligned, the default. */
  vAlign?: "top" | "center" | "bottom";
  /** w:tcPr/w:textDirection — text flow direction (→ TableCell.textDirection).
   *  Absent (or "lrTb") = normal horizontal text. */
  textDirection?: "lrTb" | "tbRl" | "btLr" | "lrTbV" | "tbRlV" | "tbLrV";
  /** w:tcPr/w:noWrap — suppress content wrapping (→ TableCell.noWrap). */
  noWrap?: boolean;
  /** w:tcPr/w:tcFitText — fit text to width (→ TableCell.fitText). */
  fitText?: boolean;
  /** w:tcPr/w:hideMark — ignore the end-of-cell mark for row height (→ TableCell.hideMark). */
  hideMark?: boolean;
}

export interface IRTableRow {
  /** w:gridBefore, w:gridAfter: so many columns are left out at the start and at the end. */
  gapBefore?: number;
  gapAfter?: number;
  cells: IRTableCell[];
  /** w:tblPrEx: its lines and padding, instead of those of the table. */
  borders?: IRBorders;
  cellMarginTwips?: IRCellMargin;
  /** w:trPr row properties (→ TableRow.props). `heightTwips`/`heightRule` from
   *  w:trHeight; `cantSplit` from w:cantSplit; `tblHeader` from w:tblHeader. */
  props?: {
    heightTwips?: number;
    heightRule?: "atLeast" | "exact";
    cantSplit?: boolean;
    tblHeader?: boolean;
    /** What the model doesn't know (see carry.ts). */
    carried?: Carried;
  };
}

export interface IRTable {
  /** See tablePlace. */
  place?: string;
  /** What the model doesn't know (see carry.ts). */
  carried?: Carried;
  kind: "table";
  rows: IRTableRow[];
  /** w:tblGrid/w:gridCol widths — become TableBlock.colFractions. */
  colWidthsTwips?: number[];
  /** w:tblPr/w:tblLayout + w:tblW → column-sizing strategy. Absent = fixed. */
  widthMode?: "fixed" | "autofitContents" | "autofitWindow";
  /** w:tblPr/w:tblW preferred TOTAL width on a fixed-layout table (→ TableBlock.preferredWidth).
   *  `preferredWidthTwips` = absolute dxa; `preferredWidthPct` = 0..100 percent. */
  preferredWidthTwips?: number;
  preferredWidthPct?: number;
  /** Fixed columns and no width: the table is as wide as its columns. */
  asWideAsColumns?: true;
  /** w:tblPr/w:jc → table alignment within the content width (→ TableBlock.align). */
  align?: "left" | "center" | "right";
  /** w:tblPr/w:tblInd preferred indent in twips (dxa) (→ TableBlock.indentPx). */
  indentTwips?: number;
  /** w:tblPr/w:bidiVisual → render columns right-to-left (→ TableBlock.bidiVisual). */
  bidiVisual?: boolean;
  /** w:tblPr/w:tblOverlap → floating-table overlap behavior (→ TableBlock.overlap). */
  overlap?: "never" | "overlap";
  /** w:tblPr/w:tblCaption → table title/caption (→ TableBlock.caption). */
  caption?: string;
  /** w:tblPr/w:tblDescription → table alt text (→ TableBlock.description). */
  description?: string;
  /** w:tblPr/w:tblStyle — table style id (its borders/shd are the cascade base). */
  styleId?: string;
  /** w:tblPr/w:tblLook — which conditional bands of the table style are active. */
  look?: { firstRow?: boolean; lastRow?: boolean; firstCol?: boolean; lastCol?: boolean; bandRows?: boolean; bandCols?: boolean };
  /** w:tblPr/w:tblBorders. */
  borders?: IRBorders;
  /** A w:tblBorders element is present — even if empty, the table explicitly
   *  declares its borders (e.g. "no borders"), suppressing the default grid. */
  bordersSpecified?: boolean;
  /** w:tblPr/w:shd → cell shading applied to every cell unless overridden, tri-state
   *  (issue #150): a CSS fill, `null` for a present-but-empty w:shd (a table-level
   *  clear of a fill inherited from the table style), or absent (inherit). */
  shd?: string | null;
  /** w:tblPr/w:tblCellMar — table-wide cell-margin default (twips) over that of the table style, the base each
   *  cell's own w:tcMar overrides per side. */
  cellMarginTwips?: IRCellMargin;
  /** Custom-field result membership — mapped onto Block.fieldId. */
  fieldId?: string;
  /** Block-level content-control ancestry (outer→inner) — mapped onto Block.sdtPath. */
  sdtPath?: string[];
}

/** A BIBLIOGRAPHY field with all it says: the list of sources, which the editor makes itself. */
export interface IRBibliography {
  kind: "bibliography";
  /** Also what isn't cited, as Word does. */
  all: boolean;
  /** By somebody in Word, and not by us. */
  locked?: true;
  fieldId?: string;
  sdtPath?: string[];
}

export type IRBlock = IRParagraph | IRTable | IRBibliography;

// ---------------------------------------------------------------------------
// Numbering (numbering.xml) — raw decode; mapToModel converts to model lists.

export interface IRListLevel {
  /** What the model doesn't know (see carry.ts). */
  carried?: Carried;
  /** Raw w:numFmt w:val ("decimal", "bullet", "lowerRoman", "none", …). */
  format: string;
  /** Raw w:lvlText w:val — "%1." pattern, or the bullet glyph for bullets. */
  lvlText: string;
  start: number;
  /** Where it stands (see `levelIndent`). */
  indent: { indentLeftPx: number; hangingPx: number };
  /** w:lvl/w:rPr — marker glyph styling (esp. the bullet font). */
  markerRunProps?: IRRunProps;
}

export interface IRListDefinition {
  /** What the model doesn't know (see carry.ts). */
  carried?: Carried;
  /** numId (the id space paragraphs reference via w:numPr/w:numId). */
  id: string;
  levels: IRListLevel[];
}

export interface IRSection {
  /** What the model doesn't know (see carry.ts). */
  carried?: Carried;
  pageWidthTwips?: number;
  pageHeightTwips?: number;
  marginTwips?: { top: number; right: number; bottom: number; left: number };
  /** w:pgMar/@w:header and @w:footer — band distances from the page edges (twips). */
  headerDistTwips?: number;
  footerDistTwips?: number;
  /** w:headerReference / w:footerReference by type — r:id into the document
   *  part's rels; the referenced parts are parsed separately. Variants are
   *  gated downstream (first by w:titlePg, even by settings evenAndOdd). */
  headerRefs?: BandRefs;
  footerRefs?: BandRefs;
  /** w:titlePg — this section has a distinct first-page header/footer. */
  titlePg?: boolean;
  /** w:cols — newspaper columns (only count > 1 is meaningful). `sep` = a
   *  separator line; `cols` = explicit per-column widths (w:equalWidth="0"). */
  columns?: {
    count: number;
    spaceTwips?: number;
    sep?: boolean;
    cols?: { wTwips: number; spaceTwips: number }[];
  };
  /** w:pgNumType w:start — restart page numbering at this value. */
  pageNumberStart?: number;
  /** w:pgNumType w:fmt, where it is roman numbers or letters. */
  pageNumberFormat?: PageNumFmt;
  /** w:pgBorders — page border box (raw twips/eighth-points, mapped downstream). */
  pageBorders?: IRPageBorders;
  /** w:lnNumType — line numbering (raw OOXML units, mapped downstream). */
  lineNumbering?: IRLineNumbering;
  /** w:sectPr/w:type on the BODY section — an even/odd page-parity start for the
   *  final section, or "continuous". Absent (or "nextPage") = a plain next-page start. */
  breakType?: "nextPage" | "evenPage" | "oddPage" | "continuous";
}

/** w:lnNumType attributes as parsed — countBy/start are plain counts; distance is
 *  twips; restart is the raw OOXML enum. Mapped to the model's LineNumbering. */
export interface IRLineNumbering {
  countBy?: number;
  start?: number;
  restart?: "continuous" | "newPage" | "newSection";
  distanceTwips?: number;
}

/** w:pgBorders edge as parsed (w:sz eighth-points, w:space points). */
export interface IRPageBorderEdge {
  style: string;
  sz?: number;
  space?: number;
  color?: string;
}
export interface IRPageBorders {
  top?: IRPageBorderEdge;
  right?: IRPageBorderEdge;
  bottom?: IRPageBorderEdge;
  left?: IRPageBorderEdge;
  offsetFrom?: "page" | "text";
}

/** Header/footer relationship ids by Word variant. */
export interface BandRefs {
  default?: string;
  first?: string;
  even?: string;
}

/** A watermark found in a header (Word's own, known by the shape's name). */
export type IRWatermark = { widthEmu: number; heightEmu: number } & (
  | { kind: "text"; text: string; fontFamily?: string; fontSizeEmu?: number; bold: boolean; italic: boolean; color?: string; opacity: number; rotated: boolean }
  | { kind: "picture"; relId: string; washout: boolean }
);

/** What a w:sectPr says about its headers and footers. A reference it leaves out is the
 *  one of the section before. */
export interface SectionBands {
  headerRefs?: BandRefs;
  footerRefs?: BandRefs;
  titlePg?: boolean;
}

export interface IRDocument {
  blocks: IRBlock[];
  section: IRSection | null;
  /** Content controls found in the body (header/footer parsing extends it). */
  sdts: Record<string, IRSdtProps>;
  /** Custom (non-built-in) complex fields captured in the body, keyed by id. */
  fields?: Record<string, FieldDef>;
  /** w:document/w:background @w:color — document-global page fill ("RRGGBB"). */
  pageColorHex?: string;
}

export type IRDrawing = Extract<IRInline, { kind: "image" | "shape" | "object" }>;
