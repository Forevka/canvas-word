// Composition root: model -> layout -> paint -> input -> editor core -> a11y.
// One-way data flow: input -> command -> transaction -> applyOp* -> new state
// -> incremental layout -> paint + caret + proxy reposition (same frame).

import { personName } from "./texts/inShared";
import { styleTitle } from "./texts/styleTitle";
import { ownLocale } from "./ui/dateForms";
import { namesEastAsianFont } from "./fonts/naturalHeights";
import { describeCaretMove, type CaretPlace } from "./a11y/caret";
import { createSpelling, withoutDeleted, type SpellcheckOptions, type Word } from "./spellcheck/spellcheck";
import { createSurfaceManager, type SurfaceManager } from "./ui/surfaceManager";
import type { Block, CharStyle, Document, EmphasisMark, ImageBlock, Paragraph, ParaStyle, ShapeBlock, ShapePreset, TableBlock, UnderlineStyle } from "@cw/shared";
import { isInCell, joinLines, parseTocInstruction } from "@cw/shared";
import type { CommentThread, DocPosition, DocSelection, UserInfo } from "@cw/shared";
import { isCollapsed, colorForId, freshId, DEFAULT_CHAR_STYLE } from "@cw/shared";
import type { ResolvedBehavior, ResolvedTheme, TouchMenuBuiltin } from "./config";
import type { Held as TouchHeld, Place, TouchMenuItem, TouchSelection } from "./input/touchSelection";
import { INDENT_STEP_PX, ZOOM_STEP } from "./uiConstants";
import { soundDocument, soundReview, adoptDocument, applyEdit, canCite, completeOp, definitionOps, onlyOnce, shareStyles, restoreBookmarks, tryApplyEdit, containerBlocks, containerOf, effectiveFractions, locateImage, locateEquation, locateShape, sliceRuns, type Op, mapPositionThrough, renumberedNotes, withNotes } from "@cw/shared";
import { bandParagraphIds, partMarks, blockById, blockIndexOf, buildTableGrid, containerListOf, gridOriginOfCell, headingLevels, isMergeField, locateParagraph, normalizeRect, paragraphAt, paragraphsOf, shapeTextParagraphIds, styleAtRuns, styleOfCharAt, textOfRuns, typingStyleAt } from "@cw/shared";
import { CITATION_STYLES, deriveCitations, displayDocument, isUkrainian, saidByRuns, isBibliography, isContentsEntry, sameShown, struckText, isDerivedField, isHiddenBookmark, isHostField, itemsOf, sourcesOf, type BibliographyData, mapSuggestion, mapThread, type MapPosition, withTableLines, applyOps, navigableBandParagraphs, tableById, applyOp, bytesToBase64 } from "@cw/shared";
import type { CellBorders, CellMargin, TableBorders } from "@cw/shared";
import { uuid } from "./app/uuid";
import { createLayoutEngine, rowMargins, type LayoutEngine } from "./layout/engine";
import {
  caretRect,
  documentEdges,
  lineEdges,
  cellRangeRects,
  comparePositions,
  isWithin,
  hitTest,
  hitTestCell,
  hitTestEquation,
  hitTestCustom,
  inlineEquationAt,
  hitTestSelectableObject,
  linkAt,
  placedHeight,
  struckAt,
  objectRect,
  listSelectableObjects,
  scopesOf,
  caretAnywhere,
  rectsEverywhere,
  storyTree,
  selectionRects,
  type ColumnBoundaryHit,
  type RowBoundaryHit,
  type GeoScope,
  type BandScope,
  type Rect,
} from "./layout/geometry";
import { tokensInBoxes, tokensOn } from "./layout/tokens";
import type { LayoutTree, Page, PlacedBlock } from "./layout/layoutTree";
import { getPages } from "./layout/pages";
import { computeTocEdits } from "./recalc/recalcToc";
import { createSdtPopup } from "./editor/sdtPopup";
import { isFingerFirst } from "./ui/touchLayout";
import { findMatches, hasWorkedOutText, replaceOps, type FindQuery, type Match } from "./editor/find";
import { createCommentController, type CommentDraft } from "./editor/commentController";
import { createPaintLayer, type RemoteCaret, type PaintLayerOptions, type ReviewDecorations } from "./paint/renderer";
import { bringIntoView, endOfFixed, scrollAlong, seenOf, seenOfWindow, watchKeyboard, zeroOfFixed } from "./paint/intoView";
import { createChildDocument, type ChildDocument, type StyleContext } from "./child/childDocument";
export type { ChildDocument, ChildContent, ChildRenderOptions, ChildEditorHandle, StyleContext } from "./child/childDocument";
import { createSelectionController } from "./input/selectionController";
import { nextReviewStop, reviewStops, wordAt, type ReviewKind, type ReviewStop } from "./editor/reviewStops";
import { createObjectFrame } from "./input/objectController";
import { bandRegionRect, createBandHoverController } from "./input/bandHoverController";
import { clipOf, createImeProxy, restOf, type Clip } from "./input/imeProxy";
import { createHeldTyping } from "./input/heldTyping";
import { createKeymapHandler, inField, type StyleKey } from "./input/keymap";
import { contentBetween } from "./input/sameContent";
import { copyCells, copyObjects, copyRange, type DocFragment, type Flavors } from "./input/clipboard";
import { copyIn, isLast, putOn, recall, recallCopy, remember, type Copied } from "./input/ownClipboard";
import { hasMath, parsePasted, type MathReader, type Pasted } from "./input/pasteHtml";
import { storeImage, storePasted } from "./input/pasteImages";
import { insertPasted, pastedImages, plainLines, plainTable } from "./editor/paste";
import { blankBand, useOfBlank, withBlank, withInsertion, type BlankBand } from "./editor/blankBand";
import { linkOf } from "./editor/links";
import { autoformat, isOnByDefault, type AutoformatRule } from "./editor/autoformat";
import { parseOoxmlFragment } from "./import/docx/fragment";
import { mediaStore, mediaUrl, registerMediaBytes } from "./media/store";
import { importDocx } from "./import/docx/importDocx";
import { showContextMenu, type ContextMenuHandle, type MenuEntry } from "./ui/contextMenu";
import { createFeatures, isReference, type Feature, type Features } from "./features";
import { lazyDialog } from "./ui/lazyDialog";
import type { SdtInspectorData, SdtInspectorHandle } from "./ui/sdtInspector";
import type { FieldConstructorOptions } from "./ui/fieldConstructor";
import { showInputDialog } from "./ui/inputDialog";
// Lazy: the equation editor carries the LaTeX toolchain — load it on the
// context-menu click, not in the core editor chunk (see editorApp.ts).
const withEquationEditor = lazyDialog(() => import("./ui/equationEditor"));
// So are other large dialogs that are opened now and then.
const withFieldConstructor = lazyDialog(() => import("./ui/fieldConstructor"));
const withReferenceDialogs = lazyDialog(() => import("./ui/referenceDialogs"));
const withStyleManager = lazyDialog(() => import("./ui/styleManager"));
const withTableProperties = lazyDialog(() => import("./ui/tableProperties"));
const withCitationDialogs = lazyDialog(() => import("./ui/citations"));
const withSdtInspector = lazyDialog(() => import("./ui/sdtInspector"), true);
const withOutdatedDialog = lazyDialog(() => import("./ui/outdatedDialog"), true);
const withTocProperties = lazyDialog(() => import("./ui/tocProperties"), true);
// Ready before somebody copies, as a copy event doesn't wait, or pastes, so that what is typed
// right after that comes after it.
let ownClip: typeof import("./input/ownClip") | null = null;
const loadOwnClip = (): Promise<void> => import("./input/ownClip").then((m) => void (ownClip = m), () => {});
/** What reads formulas; null if it couldn't be loaded. */
let pasteMath: MathReader | null | undefined;
import { captionSuggestion, equationHasNumber, numberEquationCmd, removeCaptionListCmd, updateCaptionListCmd } from "./editor/referenceCommands";
import { listsFileAnew, updateContentsCmd } from "./editor/outdated";
import type { StyleManagerHandle } from "./ui/styleManager";
import type { BorderStyleName, CellTextDir, TablePropertiesHandle } from "./ui/tableProperties";
import { createA11yMirror, imageName } from "./a11y/mirror";
import { shapeAccessibleName, describeShapeSelected, describeShapeMoved, describeShapeRotated } from "./a11y/shapeAnnounce";
import {
  changeListLevel,
  applyTableStyle,
  deleteTableRowCmd,
  deleteTableColumnCmd,
  deleteTableCmd,
  findSdtRanges,
  findFieldRanges,
  fieldAtPosition,
  insertContentControl,
  insertText,
  deleteBackward,
  deleteForward,
  deleteToType,
  deleteImage,
  removeBlockObject,
  findTableById,
  insertTableColumnCmd,
  insertTableRowCmd,
  fieldAtBlock,
  insertFieldCmd,
  insertPageNumberLine,
  editFieldCmd,
  editEquationCmd,
  editInlineEquationCmd,
  removeInlineEquationCmd,
  setEquationAlignCmd,
  setEquationScaleCmd,
  updateFieldCmd,
  type CrossRefResolvers,
  updateTocTextCmd,
  setTocSwitchesCmd,
  mergeCellsCmd,
  replaceFieldResultCmd,
  setCellsBordersCmd,
  setCellsShadingCmd,
  removeContentControl,
  wrapImageInContentControl,
  replaceSdtContent,
  replaceSdtBlockSpan,
  replaceSdtCellContent,
  sdtAtPosition,
  linkAtPosition,
  noteAtPosition,
  inlineSdtAtPosition,
  sdtStackAtPosition,
  setAlignment,
  adjustIndentCmd,
  isParagraphSelected,
  tabIndent,
  steppedFontSize,
  stepFontSize as stepFontSizeCmd,
  toggleVerticalAlign,
  setCharStyle as setCharStyleCmd,
  setImageProps,
  setShapeProps,
  setImageCropCmd,
  setImageLayer,
  bringImageToFront,
  sendImageToBack,
  moveAnchoredImage,
  setShapeLayer,
  bringShapeToFront,
  sendShapeToBack,
  moveAnchoredShape,
  groupShapes,
  ungroupShape,
  insertTextBox as insertTextBoxCmd,
  caretBehindObject,
  insertShape as insertShapeCmd,
  clampAnchorOffsetToPage,
  addShapeText,
  setLinkCmd,
  setParaProps,
  setSdtContent,
  setRowHeightCmd,
  setTableColFractionsCmd,
  setTableWidthModeCmd,
  splitParagraph,
  toggleCharStyle,
  toggleList,
  toggleSdtCheckbox,
  unmergeCellCmd,
  setTableWidthModeAtSelectionCmd,
  setTablePreferredWidthAtSelectionCmd,
  setTableAlignAtSelectionCmd,
  setCellVAlignCmd,
  setCellTextDirectionCmd,
  setRowHeightAtSelectionCmd,
  setRowPropsCmd,
  setTablePropsAtSelectionCmd,
  besideFormChoice,
  allSoFar,
  keepingFormField,
  overPlaceholder,
  selectedTemporary,
  cellRoomPx,
  selectedFormField,
  splitAtFormField,
} from "./editor/commands";
import { citationAtPosition, citationsWithoutSource, citingNow, insertBibliographyCmd, keepingCited, onlyOwnEdits, outsideCitations, removeCitationCmd, setBibliographyCmd, setCitationOrderCmd, withStyle } from "./editor/citations";
import type { CitedAtCaret } from "./ui/citationContextToolbar";
import { firstStyle, type CitationEnv, type CitationsOptions } from "./ui/citations/host";
import type { SdtType } from "@cw/shared";
import { mathToPlainText } from "@cw/shared";
import { ICONS } from "./ui/icons";
import { type CellSelection, type Command, type EditMode, type EditorState, type OnlyInText, type Transaction } from "./editor/state";
import { UndoManager, type UndoEntry } from "./editor/undo";
import { cellsIn, endPast, peersPast, selectionIn, selectionPast, takesPlace, type PeerSelection } from "./sync/caret";
import { ChangeRecorder, type ChangeSink } from "./sync/changeRecorder";
import type { Change, ChangeOrigin } from "@cw/shared";
import {
  applyReviewOp,
  byParagraph,
  cutBy,
  emptyReview,
  rangesOf,
  rebaseReview,
  untangled,
  type Fragment,
  type ReviewLayer,
  type ReviewOp,
  type ReviewOpEnvelope,
} from "@cw/shared";
import { forgetWidths } from "./layout/prepareCache";
import type { AvatarRenderer } from "./review/avatar";
import { intercept, unsuggested } from "./review/intercept";
import { decorate, rowPutBy } from "./review/decorate";
import { createDeletedView } from "./review/deletedView";
import { together } from "./review/together";
import { fittingReview, undoingReview } from "./review/reply";
import { resolveDecorations, type DecorationSpec } from "./decorations";
import { acceptSuggestion, rejectSuggestion, acceptAllSuggestions, rejectAllSuggestions, settledWith, shownSuggestions, type Resolution } from "@cw/shared";
import { say } from "./texts/en/menus";

/** Editor mode: edit (normal), suggest (edits become tracked-change records), or
 *  view (read-only — every mutation is a no-op; the old `readonly:true`).
 *  Defined in ./editor/state (imported above) and re-exported for the public API. */
export type { EditMode };

export type { ReviewOpEnvelope };

/** The formatting at the caret. Before there is one, that of the document's beginning, where
 *  the first caret goes. */
export interface CurrentFormat {
  styleId: string | null;
  fontFamily: string | null;
  fontSizePx: number | null;
  lineHeight: number | null;
  /** Character toggles at the caret (incl. the pending style) — drive the
   *  ribbon's pressed-button state. */
  bold: boolean;
  italic: boolean;
  underline: boolean;
  strikethrough: boolean;
  highlight: boolean;
  superscript: boolean;
  subscript: boolean;
  /** Run-level Font-dialog state at the caret (incl. the pending style): the
   *  caps / small-caps / double-strike quick-toggle pressed state, plus the
   *  initial values the Font dialog reads back. Booleans default false; the
   *  rest are null when unset (inherit/Word-default). */
  caps: boolean;
  smallCaps: boolean;
  doubleStrikethrough: boolean;
  underlineStyle: UnderlineStyle | null;
  underlineColor: string | null;
  positionPx: number | null;
  widthScalePct: number | null;
  letterSpacingPx: number | null;
  kerningMinPx: number | null;
  emphasisMark: EmphasisMark | null;
  outline: boolean;
  shadow: boolean;
  emboss: boolean;
  imprint: boolean;
  fitTextPx: number | null;
  /** Paragraph alignment, and which list (if any) the caret paragraph is in. */
  align: ParaStyle["align"] | null;
  /** Caret paragraph's base writing direction (RTL when w:bidi). null = mixed. */
  direction: ParaStyle["direction"] | null;
  listKind: "bullet" | "number" | null;
  /** Caret/selection context — drives which ribbon buttons are enabled. */
  imageSelected: boolean;
  /** A drawing shape is object-selected (gates the contextual Shape ribbon group). */
  shapeSelected: boolean;
  /** ≥2 drawing shapes are selected (F5) ⇒ the "Group" action is enabled. */
  multipleShapesSelected: boolean;
  /** The selected shape is a group container (F5) ⇒ the "Ungroup" action is enabled. */
  groupSelected: boolean;
  inTable: boolean;
  inContentControl: boolean;
}

export interface SearchState {
  index: number; // 1-based current match (0 = none)
  total: number;
}

/** A node the develop-mode Document-tree inspector can point at — used by both
 *  `setInspectorHighlight` (paint its region) and `revealInspectorTarget` (scroll
 *  to it). Covers every tree-node kind, each resolved to rects via the matching
 *  geometry path (whole-block box, run range, table cell, content-control, field). */
export type InspectorTarget =
  | { kind: "block"; blockId: string }
  | { kind: "run"; blockId: string; start: number; end: number }
  | { kind: "cell"; tableId: string; ri: number; ci: number }
  | { kind: "row"; tableId: string; ri: number }
  | { kind: "sdt"; sdtId: string }
  | { kind: "field"; fieldId: string }
  /** A literal page-coordinate rect (Layout-tab geometry nodes). */
  | { kind: "rect"; pageIndex: number; x: number; y: number; width: number; height: number; label?: string };

/** What the develop-mode hit-test probe resolves under the pointer — the input
 *  layer's view of a page point (caret position, content-control chain, field,
 *  table cell). Powers the inspector's Probe readout. */
export interface InspectorProbe {
  pageIndex: number;
  /** Page-local coordinates (CSS px, zoom-agnostic). */
  x: number;
  y: number;
  /** Resolved caret position, or null when the point hits no text. */
  position: { blockId: string; offset: number } | null;
  /** Content-control ancestry at the position (outer→inner sdt ids). */
  sdtChain: string[];
  /** Field id whose result contains the position, or null. */
  fieldId: string | null;
  /** Table cell under the point, or null. */
  cell: { tableId: string; row: number; col: number } | null;
}

export interface Editor {
  focus(): void;
  getDocument(): Document;
  getSelection(): DocSelection | null;
  /** The selected text by paragraph, also when table cells are selected. Empty for a caret. */
  getSelectedRanges(): { para: Paragraph; start: number; end: number }[];
  /** Move the caret/selection programmatically (null clears it). Unlike
   *  revealBlock/revealBookmark this does NOT scroll — it just sets the anchor so
   *  a following command (insert/format) targets the range. Used by agent tools. */
  setSelection(sel: DocSelection | null): void;
  /** The current layout tree (pages, placed blocks, line boxes, fragments — all
   *  page-local geometry). Read-only snapshot for diagnostics/agent inspection of
   *  text placement and rendering. */
  getLayoutTree(): LayoutTree;
  /** The pages without what suggestions have deleted, which the screen shows struck through:
   *  for counting, and for page numbers that are kept. */
  getDocumentPages(): LayoutTree;
  /** A live snapshot of this document's style context (stylesheet, list defs,
   *  content-control + field maps, page section) — what a child document shares. */
  getStyleContext(): StyleContext;
  /** Create a child document that shares this editor's live styles/fonts/theme and
   *  renders or edits a content slice on canvas (see ./child/childDocument). */
  createChild(): ChildDocument;
  getSelectedObject(): string | null;
  /** The object-selected drawing shape (fill/stroke/geometry for the shape toolbar
   *  + ribbon Shape group), or null when the selection is not a shape. */
  getSelectedShape(): ShapeBlock | null;
  /** Normalized geometry of the object-selected image OR drawing shape — size,
   *  alignment, wrap and rotation — or null when the selection is neither. Seeds
   *  the Inspector's Object section (there is no other public getter for a selected
   *  image's model size/wrap). */
  getSelectedObjectProps(): {
    kind: "image" | "shape";
    widthPx: number;
    heightPx: number;
    align: "left" | "center" | "right";
    wrap: "block" | "square";
    rotation: number;
  } | null;
  /** F5 group authoring (issue #244). `groupShapes` collapses the ≥2 selected shapes
   *  into one group container and selects it; `ungroupShape` flattens the selected
   *  group back into its child shapes; the `can*` getters gate the ribbon/menu/toolbar
   *  entries. */
  groupShapes(): void;
  ungroupShape(): void;
  canGroupShapes(): boolean;
  canUngroupShape(): boolean;
  dispatch(cmd: Command): void;
  toggleStyle(key: StyleKey): void;
  /** Absolute char patch: range -> restyle runs; collapsed -> pending style. */
  setCharStyle(patch: Partial<CharStyle>): void;
  /** Alignment routes to the selected image when one is selected. */
  align(align: ParaStyle["align"]): void;
  /** The font size a step up or down, by a point or to the next of the usual sizes. */
  stepFontSize(direction: 1 | -1, by: "point" | "preset"): void;
  /** Formatting at the caret — drives toolbar control state. */
  currentFormat(): CurrentFormat;
  /** The caret paragraph's DIRECT style (what setParaProps patches), or null when
   *  there's no caret. Seeds the Paragraph dialog's controls with the current
   *  borders/shading/spacing/flags. */
  currentParaStyle(): ParaStyle | null;
  /** Open the content-control inspector for the active control — the one at the
   *  caret, or the one wrapping the selected image. Returns false when neither is
   *  in a content control. */
  inspectContentControl(): boolean;
  /** The innermost content-control id at the caret or around the selected image,
   *  or null. Drives ribbon buttons that act on "the current control" (e.g. Remove)
   *  for both text and object (image) selections. */
  activeContentControlId(): string | null;
  /** Update every TOC entry's page number to its target's current page (the
   *  imported pre-calculated numbers are shown until the user asks for this), and
   *  its text to what the heading says once all suggestions are accepted. Contents that came with
   *  a file only follow what has changed since; no line loses its look.
   *  Returns the count of entries that changed. */
  recalculateToc(): number;
  /** Drop all cached layout and re-lay-out + repaint. Call after a FontFace the
   *  document depends on finishes loading post-mount (e.g. the lazily-loaded CJK
   *  fallback) so text re-measures against the now-available face. */
  refreshFonts(): void;
  /** Presentational zoom (1 = 100%, clamped to [.25, 5]). No relayout. */
  setZoom(zoom: number): void;
  getZoom(): number;
  /** Drawing-grid overlay (light gridline mesh on every page) + snap-to-grid for
   *  dragging anchored objects. Presentational only — no layout/model change. */
  setShowGrid(show: boolean): void;
  getShowGrid(): boolean;
  setSnapToGrid(snap: boolean): void;
  getSnapToGrid(): boolean;
  /** Grid step in document px (96dpi); drives both the mesh and snapping. */
  setGridSpacing(px: number): void;
  getGridSpacing(): number;
  /** Non-printing formatting marks (space dots, tab arrows, pilcrows, line-break
   *  arrows). Presentational overlay only — no layout/model change. */
  setShowFormattingMarks(show: boolean): void;
  getShowFormattingMarks(): boolean;
  /** Format painter: capture caret formatting, apply on the next selection. */
  armFormatPainter(sticky: boolean): void;
  cancelFormatPainter(): void;
  /** Clipboard, mirroring the Ctrl+C/X/V handlers for ribbon buttons. */
  copy(): void;
  cut(): void;
  paste(): void;
  /** Move the caret to a block's start and scroll it into view (outline pane,
   *  navigation). No-op if the block id isn't in the current document. */
  revealBlock(blockId: string): void;
  /** 1-based page number of a block in the CURRENT layout, or null when it isn't
   *  placed (e.g. not yet laid out). Used for the outline's page-number column. It is the page on
   *  the screen, with what suggestions have deleted, as in `getLayoutInfo()`; `getPages()` and a
   *  table of contents go by the document without that. */
  getBlockPage(blockId: string): number | null;
  /** Select a bookmark's range and scroll it into view (Bookmarks panel "Go To").
   *  No-op if the bookmark is missing or anchored in hidden/unplaced content. */
  revealBookmark(name: string): void;
  /** Select the whole document body (Select All button / Ctrl+A). */
  selectAll(): void;
  /** Layout summary for the status bar: total pages and the caret's 1-based page. */
  getLayoutInfo(): { pageCount: number; currentPage: number };
  /** Viewport rect of the selected image (anchor for a floating toolbar), or null. */
  getSelectedObjectRect(): { left: number; top: number; width: number; height: number } | null;
  /** Viewport rect anchoring a floating selection toolbar: the box of the current
   *  text selection's START line, or the caret box when collapsed. null when there
   *  is no selection. Coordinates are zoom-scaled client px (like
   *  getSelectedObjectRect), so a `position:fixed` overlay can sit against it. */
  getSelectionAnchorRect(): { left: number; top: number; width: number; height: number } | null;
  /** The hyperlink URL at the caret (focus position), or null when there's no
   *  selection or the caret isn't on a link. Drives the hyperlink context toolbar. */
  linkAtCaret(): string | null;
  /** Does the menu at the text for fingers stand in for the bar beside a selection, and is it
   *  seen now? Null where a mouse is used. */
  touchMenu(): { isShown: boolean } | null;
  /** Whether a phone's own keyboard comes with the focus. */
  setKeyboard(isWanted: boolean): void;
  /** Does what gives the pages less room, and scrolls to the caret if that took it out of view. */
  keepCaretSeen(change: () => void): void;
  /** Zooms with the caret where it is, or what is in the middle if the caret is out of view, also where the host's page scrolls. */
  zoomInPlace(zoom: number): void;
  /** Viewport bounding rect of a MULTI-cell table selection (2+ rows/columns), or
   *  null. Anchors the table context toolbar. */
  getCellSelectionRect(): { left: number; top: number; width: number; height: number } | null;
  /** Viewport rect of the selected EQUATION block, or null. Anchors the equation
   *  context toolbar (images use getSelectedObjectRect). */
  getSelectedEquationRect(): { left: number; top: number; width: number; height: number } | null;
  /** Viewport rect of the selected drawing SHAPE, or null. Anchors the shape
   *  context toolbar. */
  getSelectedShapeRect(): { left: number; top: number; width: number; height: number } | null;
  /** Insert a text box (rectangle shape with an empty editable body) at the caret
   *  and drop the caret inside it — the Insert → Shapes → Text Box entry. #235. */
  insertTextBox(): void;
  /** Insert a drawing shape at the caret, then select + reveal it so its handles
   *  and toolbar are armed immediately (Insert → Shapes gallery and the inline
   *  insert menu). Redirects out of a field/TOC/SDT rather than splitting it. */
  insertShape(preset: ShapePreset): void;
  /** Start (or re-enter) the selected top-level shape's text box: the "Add text" /
   *  "Edit text" gesture on the shape toolbar. Returns false when no shape is
   *  selected or it's a cell-nested shape (read-only). #235. */
  addTextToSelectedShape(): boolean;
  /** Open the equation editor for the currently selected equation block (no-op if
   *  none). Reuses the same editor the right-click "Edit Equation…" opens. */
  editSelectedEquation(): void;
  /** Ask what to update of the contents and the lists of captions, and do it. */
  openContentsUpdate(): void;
  /** Open the dialogs of References ▸ Captions. The caption is for the selected object, or
   *  for what the caret is in or right after. */
  openCaptionDialog(): void;
  openCaptionListDialog(): void;
  /** Put the caret in the header or footer of the page it is on, which begins one where there is none. */
  openHeaderFooter(band: "header" | "footer"): void;
  /** Insert a page number at the caret, or in the middle of a line of the header or footer. */
  insertPageNumber(where: "header" | "footer" | "caret"): void;
  openCrossReferenceDialog(): void;
  /** The list of captions that the caret is in (a key of `Document.tocs`), or null. */
  captionListAtCaret(): string | null;
  /** Can this equation be given a number? Not if it has one, or is in a table. */
  canNumberEquation(blockId: string): boolean;
  numberEquation(blockId: string): void;
  /** True when the caret is inside a Table-of-Contents entry paragraph. */
  caretInToc(): boolean;
  /** True when the caret is collapsed in an empty paragraph (drives the Notion-style
   *  insert menu). */
  caretInEmptyParagraph(): boolean;
  /** The review item (comment thread or tracked-change suggestion) whose range
   *  contains the caret, or null. Drives the review context toolbar. */
  reviewAtCaret(): { kind: "comment" | "suggestion"; id: string } | null;
  /** The footnote/endnote whose marker sits at the caret, or null. Drives the
   *  footnote/endnote context toolbar. */
  noteAtCaret(): { kind: "footnote" | "endnote"; id: string } | null;
  /** The citation beside the caret, or the list of sources that is selected. */
  citedAtCaret(): CitedAtCaret | null;
  getSelectedBlockRect(): { left: number; top: number; width: number; height: number } | null;
  /** Open the box that cites sources at the caret, or that edits a citation. */
  openCitation(fieldId?: string): void;
  /** Open the document's sources, or one of them. */
  openSources(tag?: string): void;
  insertBibliography(): void;
  /** Move the caret into a note's body (first paragraph) and scroll it into view.
   *  No-op if the note has no body. */
  goToNote(kind: "footnote" | "endnote", id: string): void;
  /** Delete the selected image and clear the object selection. */
  deleteSelectedObject(): void;
  // ---- develop-mode Document-tree inspector --------------------------------
  /** Paint a devtools-style highlight over an inspector node's region on the
   *  canvas (block, run range, table cell, content control, or field). Pass null
   *  to clear. Presentational only — no model/selection change. */
  setInspectorHighlight(target: InspectorTarget | null): void;
  /** Scroll an inspector node into view (and move the caret into text targets, so
   *  it mirrors clicking there). Handles every node kind — paragraphs, runs,
   *  images, tables, cells, content controls, and fields. */
  revealInspectorTarget(target: InspectorTarget): void;
  /** Turn the develop-mode hover signal (EditorOptions.onInspectorHover) on/off.
   *  The inspector panel enables it while open and disables it on close, so the
   *  canvas→tree reverse highlight costs nothing when no inspector is attached. */
  setInspectorActive(active: boolean): void;
  /** Turn the develop-mode hit-test probe (EditorOptions.onInspectorProbe) on/off. */
  setInspectorProbe(active: boolean): void;
  /** Develop-mode layout overlay toggle drawn on the canvas — kinds: blockBoxes,
   *  lineBoxes, fragments, baselines, margins, cells, pageInfo. Presentational. */
  setDebugOverlay(kind: string, on: boolean): void;
  /** Find & replace. search() highlights all matches and returns state. */
  search(query: string, opts?: { matchCase?: boolean; wholeWord?: boolean }): SearchState;
  searchNav(dir: 1 | -1): SearchState;
  searchReplaceCurrent(replacement: string): SearchState;
  searchReplaceAll(replacement: string): number;
  searchClear(): void;
  undo(): void;
  redo(): void;
  /** Whether there is a recorded edit to undo / an undone edit to redo — for
   *  greying out an Undo/Redo control. */
  canUndo(): boolean;
  canRedo(): boolean;
  /** The document-history change log recorded this session (ordered). The base
   *  snapshot taken at load + this log reconstructs the current document. */
  getChangeLog(): Change[];
  /** The local version: number of changes recorded since load. */
  getChangeHead(): number;
  /** Show `next`, which differs from the current document by a collaborator's edit;
   *  `via` is that edit as ops on the current document, for moving the caret, comments
   *  and undo history along. Not recorded, and not undoable here. `ownEnd`: where what this user
   *  typed last ends, before it. A caret there stays in front of what others put right there. `by`:
   *  the peer whose edit it is. `typedNow`: where that ends in `next`, if a version was restored
   *  while some of it wasn't saved. */
  applyRemote(next: Document, via: Op[], ownEnd?: DocPosition | null, by?: string, typedNow?: DocPosition | null): void;
  /** A version was restored for this user, and nothing has changed since. `takeBack` undoes
   *  that (see UndoEntry). */
  restored(takeBack: (changed: boolean) => void): void;
  /** Upsert a remote collaborator's caret (rebased through edits, rendered with
   *  their name). `selection` null hides their caret. */
  setPeerPresence(siteId: string, user: UserInfo | undefined, selection: PeerSelection | null): void;
  /** Remove a collaborator's caret (they left). */
  removePeer(siteId: string): void;
  /** True when the editor was created in view-only mode (mutations are no-ops). */
  isReadonly(): boolean;
  // ---- review layer (track changes + comments) ----------------------------
  /** Current editor mode. */
  getMode(): EditMode;
  /** Switch mode. Returns false if `mode` isn't in `allowedModes`. */
  setMode(mode: EditMode): boolean;
  /** Replace the embedder's custom decorations (paint-only overlays at document
   *  coordinates). Resolved against the current layout and re-resolved after each
   *  edit. Pass [] to clear. */
  setDecorations(specs: DecorationSpec[]): void;
  /** Force a re-resolve + repaint of the current decorations (e.g. after the
   *  embedder mutated a spec object in place). */
  invalidateDecorations(): void;
  /** Read-only snapshot of the review overlay. */
  getReview(): ReviewLayer;
  /** Replace the review overlay (e.g. a rehydrated snapshot loaded on join) and
   *  repaint. Used by the collab join flow after the document is mounted. */
  seedReview(layer: ReviewLayer): void;
  /** Scroll to and select a suggestion or comment thread by id (panel "go to"). */
  revealReview(id: string): void;
  /** Scroll to the text a comment is about, if it is still there. The keyboard doesn't go along,
   *  and the caret only with `caret`. */
  scrollToComment(threadId: string, caret?: boolean): void;
  /** Go to the next or previous open comment or suggestion, round the document. */
  goToReview(kind: ReviewKind, direction: 1 | -1): void;
  /** Accept or reject the suggestion at the caret, and go to the next one. With none at the
   *  caret it only goes there. */
  settleSuggestion(accept: boolean): void;
  /** Draw this over the pages instead of the review layer: for a view with changes of its own. */
  drawReview(draw: (tree: LayoutTree) => ReviewDecorations): void;
  /** Scroll until this part of a page is in the middle. */
  revealRect(rect: Rect): void;
  acceptSuggestion(id: string): void;
  rejectSuggestion(id: string): void;
  acceptAllSuggestions(): void;
  rejectAllSuggestions(): void;
  /** The roster of @-mentionable users (set in the constructor / setKnownUsers). */
  getKnownUsers(): UserInfo[];
  /** Update the @-mentionable user roster at runtime. */
  setKnownUsers(users: UserInfo[]): void;
  /** Turn spellcheck on with these sources, or off with null. */
  setSpellcheck(opts: SpellcheckOptions | null): void;
  /** Go to the next misspelled word and offer corrections for it. */
  nextMistake(): void;
  /** Add a comment thread anchored to the current selection (start===end ⇒ a
   *  point comment). `body` is a rich fragment; `mentions` are tagged users.
   *  Returns the new thread id, or null if there's no selection. */
  addComment(body: Fragment, mentions?: UserInfo[]): string | null;
  /** Open the floating comment composer anchored to the current selection, or the word at the
   *  caret (Google-Docs-style bubble). No-op in view mode. */
  startComment(): void;
  replyToComment(threadId: string, body: Fragment, mentions?: UserInfo[]): void;
  resolveThread(threadId: string, resolved?: boolean): void;
  /** Apply a review op that arrived from a collaborator (already anchor-rebased
   *  to the local doc by the caller). Not recorded/broadcast. */
  applyRemoteReviewOp(op: ReviewOp): void;
  /** The server refused this local op: take off the page what it added, and don't offer to
   *  undo it. What else it changed is the server's to restore (seedReview). */
  dropReviewOp(op: ReviewOp): void;
  /** Open the comment composer with this in it. False if it can't be shown. */
  openCommentDraft(draft: CommentDraft): boolean;
  /** Close the comment composer, and get what was written in it. */
  takeCommentDraft(): CommentDraft | null;
  /** Whether something that was typed is neither in the document nor in a message yet. */
  holdsText(): boolean;
  destroy(): void;
}

export interface EditorOptions {
  /** Shared dialog/overlay arbiter of the owning editor. A bare createEditor()
   *  makes (and disposes) its own. */
  surfaces?: SurfaceManager;
  /** Reuse a pre-warmed layout engine (its caches) instead of a fresh one. */
  engine?: LayoutEngine;
  /** Fires after any selection or document change (toolbar sync). */
  onChange?: () => void;
  /** Fires after the zoom changes (toolbar/wheel), for a zoom indicator. */
  onZoomChange?: (zoom: number) => void;
  /** Document id this editor session is editing — stamped onto every recorded
   *  Change. Defaults to "local". */
  docId?: string;
  /** Fires for each committed Change (the document-history log entry). The
   *  SyncClient subscribes here to ship edits to the server. */
  onChangeRecorded?: ChangeSink;
  /** Fires whenever the local selection/caret moves (for presence broadcast). */
  onSelectionChange?: (selection: DocSelection | null) => void;
  /** Fires when what is searched for has been counted again, as after an edit. */
  onSearchChange?: (state: SearchState) => void;
  /** Request the host's styled hyperlink editor for the current selection (the
   *  same popover the ribbon/context-toolbar use). Lets the right-click menu open
   *  it instead of a native prompt(). `currentUrl` is the existing link, or null
   *  when inserting. The host applies the result to the selection itself. */
  onEditLink?: (currentUrl: string | null) => void;
  /** View-only mode: the document renders and stays selectable/copyable, but
   *  every mutation (typing, paste, undo/redo, structural edits) is a no-op.
   *  Remote collaborator edits still apply — a read-only client tracks a live
   *  session, it just can't author. Equivalent to `mode: "view"`. */
  readonly?: boolean;
  /** Initial editor mode. Defaults to "view" when `readonly`, else "edit". */
  mode?: EditMode;
  /** Modes the user may switch to (the mode picker is constrained to these and
   *  setMode rejects others). Omit ⇒ all three. */
  allowedModes?: EditMode[];
  /** Local user identity — attributed onto suggestions/comments authored here.
   *  Without it, suggest mode falls back to anonymous attribution. */
  user?: UserInfo;
  /** Users that can be @-mentioned in comments (the embedder owns the roster).
   *  Updatable at runtime via setKnownUsers. */
  knownUsers?: UserInfo[];
  /** Draws a person in the comment composer and the @-mention list; initials without it. */
  avatar?: AvatarRenderer;
  /** Where spelling is checked. Without it there is no spellcheck. */
  spellcheck?: SpellcheckOptions;
  /** Where sources come from besides the document, and the styles to cite them in. */
  citations?: CitationsOptions;
  /** Whether what brings sources can be sent on: an older server doesn't know the operations. */
  takesCitations?: () => boolean;
  /** The same for styles one at a time: an older one gets all of them. */
  takesStyles?: () => boolean;
  /** Whether others write in the document too, and it can have what this editor isn't given. */
  shared?: () => boolean;
  /** Seed the review overlay (e.g. a layer loaded from the backend). */
  review?: ReviewLayer;
  /** Fires after the review overlay changes (suggestion/comment added, resolved,
   *  rebased) — for panels + the embedder. */
  onReviewChanged?: (review: ReviewLayer) => void;
  /** Fires for each locally-authored review op (suggest mode, accept/reject,
   *  comments). The SyncClient ships these on the review channel; persistence
   *  appends them. */
  onReviewOpRecorded?: (op: ReviewOp) => void;
  /** Can the server take a list of figures? One before protocol version 2 can't. */
  takesCaptionLists?: () => boolean;
  /** Allow comments (not edits) while the mode is "view". */
  commentOnly?: boolean;
  /** The mode changed to one without comments while this was being written. */
  onCommentLeft?: (draft: CommentDraft) => void;
  /** The editor started (true) or stopped (false) showing something it has not
   *  recorded: text being composed, a border being dragged, a style preview. */
  onPreview?: (active: boolean) => void;
  /** Has the host bound these keys to a command of its own? It keeps them, except for undo,
   *  bold and the like. */
  isHostShortcut?: (ev: KeyboardEvent) => boolean;
  /** Alt+F10: put the keyboard focus on the toolbar. */
  onFocusToolbar?: () => void;
  /** What the user went on typing after somebody else had deleted the place. Without this it goes where the caret is then. */
  onUnplaced?: (text: string) => void;
  /** Fires when the mode changes (picker / setMode). */
  onModeChanged?: (mode: EditMode) => void;
  /** Whether the editor may do this by itself while somebody types; asked every time. */
  autoformat?: (rule: AutoformatRule) => boolean;
  /** Something that the user should know, such as a picture that could not be pasted. */
  onNotice?: (message: string, kind?: "info") => void;
  /** Show the thread and put the keyboard where a reply is written. */
  onReply?: (threadId: string) => void;
  /** Resolve a custom field's content from the host (e.g. its backend). Invoked by
   *  the "Update Field" context-menu action for a non-built-in field; the result is
   *  imported and spliced in as the field's new result. Absent ⇒ no refresh. */
  resolveField?: FieldResolver;
  /** Open the host's shape fill picker for the selected shape — wired into the
   *  right-click "Fill…" entry so it reaches the same popover the ribbon/floating
   *  toolbar use. The host anchors it (e.g. to the shape). Absent ⇒ no Fill entry. */
  onShapeFillMenu?: () => void;
  /** Open the host's shape outline picker (colour + width + dash) for the selected
   *  shape — wired into the right-click "Outline…" entry. Absent ⇒ no Outline entry. */
  onShapeOutlineMenu?: () => void;
  /** Paint-surface tuning passed to the canvas layer — e.g. `{ chrome: false }`
   *  to drop page shadow/gaps for an embedded child-document editor. */
  paintOptions?: PaintLayerOptions;
  /** Resolved color theme (per-instance). Threaded into the paint layer; omit ⇒
   *  the library default look. */
  theme?: ResolvedTheme;
  /** Resolved behavior tuning (zoom step/clamp, indent step). Omit ⇒ defaults. */
  behavior?: ResolvedBehavior;
  /** Develop-mode hook: fires as the pointer moves over the page with the blockId
   *  of the top-level body block under the cursor (or null when over none). Only
   *  emitted while the Document-tree inspector is attached (see setInspectorActive)
   *  — it powers the canvas→tree reverse-highlight and stays dormant otherwise. */
  onInspectorHover?: (blockId: string | null) => void;
  /** Develop-mode hit-test probe: fires as the pointer moves with the resolved
   *  page point (caret position, sdt chain, field, cell), or null when off-page.
   *  Only emitted while `setInspectorProbe(true)` — dormant otherwise. */
  onInspectorProbe?: (probe: InspectorProbe | null) => void;
  /** Host hook: open a "Size & Position" authoring dialog for the currently selected
   *  drawing shape (numeric width/height/rotation/offset). Wired by the app chrome
   *  to `showShapeSizePosition`; when absent, the shape context menu omits the entry. */
  onEditShapeSizePosition?: () => void;
  /** What the host leaves out, and whom to tell what is used. Absent ⇒ everything is offered. */
  features?: Features;
  /** Selecting with a finger, and the menu at the text. Absent ⇒ both, as they come. */
  touch?: { selection: boolean; menu?: (TouchMenuBuiltin | TouchMenuItem)[] | null; formatting?: TouchMenuItem[]; isFormattingAtCaret?: boolean };
  /** The keyboard of a phone came or went: what the host's page lays out for it is done here. */
  onKeyboard?: () => void;
  /** What bars over the text leave of the window. */
  room?: () => { top: number; bottom: number } | null;
  /** Whether it comes with the focus, to begin with. Absent ⇒ it does. */
  hasKeyboard?: () => boolean;
  /** That menu came or went. */
  onTouchMenu?: () => void;
  /** Search the document, for a text if one is selected. */
  onFind?: (text: string | null) => void;
}

/** Request passed to a custom-field resolver. */
export interface FieldResolveRequest {
  /** The field's id (Document.fields key). */
  fieldId: string;
  /** Field keyword, uppercased (e.g. "MYCHART"). */
  name: string;
  /** The verbatim field instruction (e.g. ` MYCHART "sales-2026" `). */
  instruction: string;
  /** The collaboration doc id, when the session has one. */
  docId?: string;
}

/** What a field resolver returns:
 *  - a full **.docx** (ArrayBuffer / Uint8Array / Blob) — RECOMMENDED: imported
 *    through the same pipeline as opening a document, so images, tables, lists and
 *    styles all come through (media is content-addressed and survives export);
 *  - or an **OOXML fragment string** (w:p / w:tbl, or a w:document) for simple,
 *    text-only results (no embedded media). */
export type FieldResult = string | ArrayBuffer | Uint8Array | Blob;

/** Host hook: produce a field's result for the given request. */
export type FieldResolver = (req: FieldResolveRequest) => Promise<FieldResult>;

/** Turn a resolver result into model blocks: a .docx goes through the full import
 *  pipeline (worker + media re-homing, so images render and export); an OOXML
 *  fragment string is parsed media-free. */
async function fieldResultToBlocks(result: FieldResult): Promise<Block[]> {
  if (typeof result === "string") return result.trim() === "" ? [] : parseOoxmlFragment(result);
  // ArrayBuffer / Blob pass straight to importDocx; wrap a Uint8Array in a Blob
  // (sidesteps SharedArrayBuffer typing and any subarray view offset).
  const input =
    result instanceof ArrayBuffer || result instanceof Blob ? result : new Blob([new Uint8Array(result)]);
  return (await importDocx(input)).doc.blocks;
}

/** Deep-clone a block list with ONE content control's run markers removed, so the
 *  control's content can be edited as a plain mini-document in a child editor — no
 *  nested control frame, and no chance of producing a second copy of the SDT. The
 *  commit (replaceSdt*) re-applies the marker, re-wrapping the whole result. */
function stripSdtMarker(blocks: Block[], sdtId: string): Block[] {
  const clone = structuredClone(blocks);
  const strip = (path: string[] | undefined): string[] | undefined => {
    if (!path) return undefined;
    const next = path.filter((x) => x !== sdtId);
    return next.length > 0 ? next : undefined;
  };
  const walk = (bs: Block[]): void => {
    for (const b of bs) {
      const bp = strip(b.sdtPath);
      if (bp) b.sdtPath = bp;
      else delete b.sdtPath;
      if (b.kind === "paragraph") {
        for (const r of b.runs) {
          const rp = strip(r.style.sdtPath);
          if (rp) r.style.sdtPath = rp;
          else delete r.style.sdtPath;
        }
      } else if (b.kind === "table") {
        for (const row of b.rows) for (const c of row.cells) walk(c.blocks);
      }
    }
  };
  walk(clone);
  return clone;
}

export function createEditor(
  container: HTMLElement,
  initialDoc: Document,
  options: EditorOptions = {},
): Editor {
  const engine = options.engine ?? createLayoutEngine();
  const surfaces = options.surfaces ?? createSurfaceManager(container, () => proxy.focus());
  const features = options.features ?? createFeatures();
  let destroyed = false; // a dialog may still be loading
  const unwatchKeyboard = watchKeyboard();
  // Editor mode. "view" short-circuits the mutation pipeline (commit/undo/redo)
  // so the document can be read/selected/copied but never authored; remote ops
  // bypass it. "suggest" routes edits through the review interceptor. `readonly`
  // captures the INITIAL view state for construction-time affordance gating;
  // the mutation gates below check `mode` so a runtime switch to view is honored.
  let mode: EditMode = options.mode ?? (options.readonly ? "view" : "edit");
  const allowedModes = options.allowedModes;
  // Editors nested in this one (previews, style samples) share its surfaces.
  /** They listen to the page, which would keep this editor in memory after it is destroyed. */
  const children = new Set<ChildDocument>();
  const makeChildEditor: typeof createEditor = (host, childDoc, o) => createEditor(host, childDoc, { ...o, surfaces });
  const readonly = mode === "view";
  // Multiplicative zoom step (toolbar +/- and Ctrl+wheel) — per-instance.
  const zoomStep = options.behavior?.zoomStep ?? ZOOM_STEP;
  const paint = createPaintLayer(container, {
    ...options.paintOptions,
    ...(options.theme ? { theme: options.theme } : {}),
    ...(options.behavior ? { zoomMin: options.behavior.zoomMin, zoomMax: options.behavior.zoomMax } : {}),
  });
  /** Map a page-local rect (doc px) to zoom-scaled client/viewport px via its page
   *  element — the anchor transform for every floating overlay (image / selection /
   *  link toolbars). Returns null if the page isn't currently mounted. */
  const pageRectToClient = (
    pageIndex: number,
    x: number,
    y: number,
    width: number,
    height: number,
  ): { left: number; top: number; width: number; height: number } | null => {
    const ph = paint.getPageElement(pageIndex);
    if (!ph) return null;
    const z = paint.getZoom();
    const pr = ph.getBoundingClientRect();
    return { left: pr.left + x * z, top: pr.top + y * z, width: width * z, height: height * z };
  };
  const undoMgr = new UndoManager();
  // Document history: every committed edit (and undo/redo, as forward ops) is
  // recorded as a Change. The base snapshot + this ordered log reconstructs any
  // version (see shared/replay).
  const recorder = new ChangeRecorder(options.docId ?? "local", options.onChangeRecorded);
  // Review overlay (track changes + comments) — a SIBLING of `doc`, never folded
  // into it. Anchors ride mapPosition exactly like bookmarks (rebaseReviewLayer).
  let review: ReviewLayer = options.review ? untangled(byParagraph(soundDocument(initialDoc), soundReview(options.review))) : emptyReview(options.docId ?? "local", recorder.head());

  let doc = partMarks(soundDocument(initialDoc));
  const deletedView = createDeletedView();
  let tree: LayoutTree = engine.layout(doc, undefined, { arrange: deletedView.of(doc, review), struck: struckText(review) });
  let selection: DocSelection | null = null;
  /** The word that is being composed: shown in the text, but not recorded yet. */
  let transient: { at: DocPosition; len: number } | null = null;
  /** The same once it was recorded in the middle of it, as something else was done to the text: where it is, as long as
   *  nobody has changed it. The keyboard goes on with it, so what comes takes its place. */
  let kept: { start: DocPosition; end: DocPosition; text: string } | null = null;
  /** What is being recorded of it, and where it ends if that isn't at the caret. */
  let keeping: { text: string; end?: DocPosition } | null = null;
  let clickedObject = false; // by somebody who can't select it
  let cellSelection: CellSelection | null = null; // rectangular table-cell selection
  let pendingStyle: Partial<CharStyle> | null = null;
  let activeStory: BandScope | null = null; // header/footer story-edit scope
  let savedBodySelection: DocSelection | null = null; // restored on story exit
  let decorationSpecs: DecorationSpec[] = []; // embedder custom decorations (paint-only)
  // The drawing shape whose text box body is being caret-edited, or null. Set on
  // double-click / Enter into a text box; cleared on Escape / click-away. While
  // set, geometry queries scope to the shape's nested sub-flow (#219).
  let activeShapeText: string | null = null;
  paint.setTree(tree);

  const state = (): EditorState => ({ doc, selection, cellSelection, pendingStyle, ...(options.shared?.() ? { shared: true } : {}), ...(mode === "suggest" ? { review } : {}), suggested: review });
  /** Page index a placed shape currently lives on (for its edit scope). */
  const shapePageIndex = (shapeId: string): number => {
    for (const page of tree.pages) {
      if (page.blocks.some((b) => b.blockId === shapeId && b.shape?.text)) return page.index;
    }
    return 0;
  };
  /** The geometry scope for the active shape text box, or null when not editing one. */
  const shapeScope = (): GeoScope | null =>
    activeShapeText ? { shape: activeShapeText, pageIndex: shapePageIndex(activeShapeText) } : null;
  const scope = (): GeoScope | undefined => activeStory ?? shapeScope() ?? undefined;
  /** The pages, to look for pictures, shapes and tables on. */
  const objects = (): LayoutTree => storyTree(tree, activeStory);

  /** What the open header or footer begins with, should it have nothing to write in. */
  let blank: BlankBand | null = null;
  /** The document without that paragraph, while `doc` has it: nobody else gets to know of it. */
  let bare: Document | null = null;
  const takeBlank = (): void => {
    if (bare) [doc, bare] = [bare, null];
  };
  const putBlank = (): void => {
    const filled = blank && !bare ? withBlank(doc, blank) : null;
    if (filled) [doc, bare] = [filled, doc];
  };
  /** The end of what is in the open header or footer. */
  const endOfStory = (): DocSelection | null => {
    const last = blank && navigableBandParagraphs(doc, blank.where).at(-1);
    const end = last && { blockId: last.id, offset: textOfRuns(last.runs).length };
    return end ? { anchor: end, focus: end } : null;
  };

  // ---- selection visuals + proxy follow ----------------------------------

  const SDT_LABELS: Record<string, string> = {
    richText: say("menus.richText"),
    plainText: say("menus.text"),
    checkbox: say("menus.checkBox"),
    dropDown: say("menus.dropDownList"),
    comboBox: say("menus.comboBox"),
    date: say("menus.date"),
  };

  /** Vertical extent (top, bottom) a placed block occupies on its page —
   *  paragraphs measure their line stack, images/tables their box. */
  const placedBlockVBounds = (pb: PlacedBlock): [number, number] => {
    if (pb.table) return [pb.table.y, pb.table.y + pb.table.height];
    if (pb.image) return [pb.y, pb.y + pb.image.height];
    let top = pb.y;
    let bot = pb.y;
    for (const l of pb.lines) {
      const ly = pb.y + l.y;
      if (ly < top) top = ly;
      if (ly + l.height > bot) bot = ly + l.height;
    }
    return [top, bot];
  };

  /** Body block-level controls (those wrapping WHOLE paragraphs/tables, like
   *  Word's boundingBox appearance) draw ONE frame per page spanning the full
   *  content column from the first block's top to the last block's bottom — not
   *  ragged per-line rects. Returns null for inline / cell-hosted controls, which
   *  keep the text-shaped highlight.
   *
   *  The importer's block-level tag (tagBlockSdt) covers EVERY paragraph it
   *  touches in full — including all cells of a contained table — whereas an
   *  inline control leaves partial coverage. So "every range is whole-paragraph"
   *  means block-level; a cell paragraph's range maps back to its top-level table
   *  via locateParagraph, letting an SDT that wraps a heading + table be framed. */
  /** Union the vertical extent of a set of top-level body blocks into one framed
   *  box per page (a span can break across pages). */
  const boxRectsForBlockIds = (ids: Set<string>): Rect[] => {
    const byPage = new Map<number, { top: number; bot: number; page: Page }>();
    for (const page of tree.pages) {
      for (const pb of page.blocks) {
        if (!ids.has(pb.blockId)) continue;
        const [t, b] = placedBlockVBounds(pb);
        const cur = byPage.get(page.index);
        if (cur) {
          cur.top = Math.min(cur.top, t);
          cur.bot = Math.max(cur.bot, b);
        } else byPage.set(page.index, { top: t, bot: b, page });
      }
    }
    const rects: Rect[] = [];
    for (const { top, bot, page } of byPage.values()) {
      rects.push({ pageIndex: page.index, x: page.marginPx.left, y: top, width: page.widthPx - page.marginPx.left - page.marginPx.right, height: bot - top });
    }
    return rects;
  };

  const blockLevelSdtRects = (id: string): Rect[] | null => {
    const body = containerBlocks(doc, "body");
    // A control is block-level only when top-level body blocks (paragraph/table/
    // image) carry its id on Block.sdtPath — then frame the whole contiguous span
    // (incl. a wrapped table). Everything else — including an INLINE control that
    // happens to fill a whole cell paragraph — is text-shaped: return null so the
    // caller frames the run rects, not the containing block/table.
    const blockIdxs: number[] = [];
    body.forEach((b, i) => { if (b.sdtPath?.includes(id)) blockIdxs.push(i); });
    if (blockIdxs.length === 0) return null;
    const lo = Math.min(...blockIdxs);
    const hi = Math.max(...blockIdxs);
    const ids = new Set(body.slice(lo, hi + 1).map((b) => b.id));
    const rects = boxRectsForBlockIds(ids);
    return rects.length > 0 ? rects : null;
  };

  /** Image-only controls inside table cells: blockLevelSdtRects only scans body
   *  top-level blocks and findSdtRanges only walks paragraph runs, so a control
   *  whose sole content is an image sitting in a cell would frame nothing. Frame
   *  the image itself (a top-level image-only control already frames via the
   *  block-level path, since the image is a body block). */
  const cellImageSdtRects = (id: string): Rect[] => {
    const rects: Rect[] = [];
    for (const b of doc.blocks) {
      if (b.kind !== "table") continue;
      for (const row of b.rows)
        for (const cell of row.cells)
          for (const cb of cell.blocks)
            if (cb.kind === "image" && cb.sdtPath?.includes(id)) {
              const r = objectRect(tree, cb.id);
              if (r) rects.push(r);
            }
    }
    return rects;
  };

  /** Frame + label for one control id: a single bounding box for block-level
   *  controls (Word's boundingBox chrome), else text-shaped per-line rects. */
  const sdtLayerFor = (id: string): { rects: Rect[]; label: string } | null => {
    const props = doc.sdts?.[id];
    if (!props) return null;
    const rects =
      blockLevelSdtRects(id) ?? [
        ...findSdtRanges(doc, id).flatMap((r) =>
          selectionRects(tree, { anchor: { blockId: r.blockId, offset: r.start }, focus: { blockId: r.blockId, offset: r.end } }, scope()),
        ),
        ...cellImageSdtRects(id),
      ];
    if (rects.length === 0) return null;
    return { rects, label: props.alias ?? SDT_LABELS[props.type] ?? say("menus.contentControl") };
  };

  /** SDT ancestry (outer→inner) of a selected image — the caret-less analogue of
   *  sdtStackAtPosition: the wrapping table's block path (for a cell image) then
   *  the image block's own path. Lets selecting an image inside a control still
   *  raise the control chrome + light up the ribbon, so its membership is visible. */
  const objectSdtChain = (blockId: string): string[] => {
    const loc = locateImage(doc, blockId);
    if (!loc) return [];
    const table = loc.kind === "cell" ? doc.blocks[loc.bi] : undefined;
    const tablePath = table?.kind === "table" ? table.sdtPath ?? [] : [];
    return [...tablePath, ...(loc.image.sdtPath ?? [])];
  };

  // Content-control chrome: an OUTER→INNER stack of frames (concentric, with a
  // breadcrumb tab) for the nested controls under the caret OR the pointer. Hover
  // takes precedence over the caret so the user can inspect any control by pointing.
  let caretSdtChain: string[] = [];
  let hoverSdtChain: string[] = [];
  const sdtChainKey = (ids: string[]): string => ids.join(">");
  const renderSdtAdornment = (): void => {
    const chain = hoverSdtChain.length > 0 ? hoverSdtChain : caretSdtChain;
    paint.setSdtAdornment(chain.length > 0 ? chain.map(sdtLayerFor).filter((l): l is { rects: Rect[]; label: string } => l !== null) : null);
  };

  /** Word's active-control chrome, recomputed from the caret — or, when an image
   *  object is selected (which clears the text caret), from that image's control
   *  ancestry, so a picture inside a control still shows its frame + breadcrumb.
   *  Cleared when neither is in a control (unless the pointer is hovering one). */
  const updateSdtAdornment = (): void => {
    const focus = selection?.focus;
    caretSdtChain = focus
      ? sdtStackAtPosition(doc, focus)
      : selectedObject
        ? objectSdtChain(selectedObject)
        : [];
    renderSdtAdornment();
  };

  let lastHoverKey = "";
  /** Highlight the nested control chain under the pointer (skipped while dragging
   *  or when an object is selected). */
  const updateHoverAdornment = (clientX: number, clientY: number, buttons: number): void => {
    let chain: string[] = [];
    if (buttons === 0 && !selectedObject) {
      const pt = paint.clientToPage(clientX, clientY);
      if (pt && pt.inside) {
        const pos = hitTest(tree, pt.pageIndex, pt.x, pt.y, scope());
        if (pos) chain = sdtStackAtPosition(doc, pos);
      }
    }
    const key = sdtChainKey(chain);
    if (key === lastHoverKey) return;
    lastHoverKey = key;
    hoverSdtChain = chain;
    renderSdtAdornment();
  };

  // ---- develop-mode Document-tree inspector --------------------------------
  // Two cooperating signals for the floating inspector panel: tree→canvas (paint a
  // node's region on demand) and canvas→tree (emit the block under the pointer).
  // Both are inert unless the panel turns the hover signal on via setInspectorActive,
  // so non-develop embeds pay nothing.
  let inspectorActive = false;
  let lastInspectorHover: string | null = null;
  let probeActive = false;
  let lastProbeKey = "";
  // Any-kind block lookup across body blocks + table cells (blockById finds only
  // paragraphs). Used to pick the right doc→rect strategy per node kind.
  const findBlockDeep = (blocks: Block[], id: string): Block | undefined => {
    for (const b of blocks) {
      if (b.id === id) return b;
      if (b.kind === "table") {
        for (const row of b.rows) for (const cell of row.cells) {
          const hit = findBlockDeep(cell.blocks, id);
          if (hit) return hit;
        }
      }
    }
    return undefined;
  };
  // Resolve any inspector node to its painted rects + a label, reusing the same
  // geometry the live adornments use (objectRect/selectionRects/cellRangeRects/
  // sdtLayerFor/field rects). Powers both the hover highlight and the scroll-to.
  const inspectorRectsFor = (t: InspectorTarget): { rects: Rect[]; label: string } | null => {
    if (t.kind === "block") {
      const block = findBlockDeep(doc.blocks, t.blockId);
      if (!block) return null;
      if (block.kind === "image") {
        const r = objectRect(tree, t.blockId);
        return r ? { rects: [r], label: "image" } : null;
      }
      if (block.kind === "equation") {
        const r = objectRect(tree, t.blockId);
        return r ? { rects: [r], label: "equation" } : null;
      }
      if (block.kind === "paragraph") {
        const len = textOfRuns(block.runs).length;
        const rects = selectionRects(tree, { anchor: { blockId: t.blockId, offset: 0 }, focus: { blockId: t.blockId, offset: len } }, scope());
        // Empty paragraph (no runs) — fall back to its full-width block box.
        const boxed = rects.length > 0 ? rects : boxRectsForBlockIds(new Set([t.blockId]));
        return boxed.length > 0 ? { rects: boxed, label: "¶" } : null;
      }
      // Table: the placed block's full-width box (selectionRects has no text anchor).
      const rects = boxRectsForBlockIds(new Set([t.blockId]));
      return rects.length > 0 ? { rects, label: "table" } : null;
    }
    if (t.kind === "run") {
      const rects = selectionRects(tree, { anchor: { blockId: t.blockId, offset: t.start }, focus: { blockId: t.blockId, offset: t.end } }, scope());
      return rects.length > 0 ? { rects, label: "run" } : null;
    }
    if (t.kind === "cell") {
      const found = findTableById(doc, t.tableId);
      if (!found) return null;
      const origin = gridOriginOfCell(buildTableGrid(found.table), t.ri, t.ci);
      if (!origin) return null;
      const cell = found.table.rows[t.ri]?.cells[t.ci];
      const rects = cellRangeRects(tree, t.tableId, origin.row, origin.col, origin.row + (cell?.rowSpan ?? 1) - 1, origin.col + (cell?.colSpan ?? 1) - 1);
      return rects.length > 0 ? { rects, label: "cell" } : null;
    }
    if (t.kind === "row") {
      const found = findTableById(doc, t.tableId);
      if (!found) return null;
      const grid = buildTableGrid(found.table);
      const rects: Rect[] = [];
      (found.table.rows[t.ri]?.cells ?? []).forEach((cell, ci) => {
        const origin = gridOriginOfCell(grid, t.ri, ci);
        if (origin) rects.push(...cellRangeRects(tree, t.tableId, origin.row, origin.col, origin.row + (cell.rowSpan ?? 1) - 1, origin.col + (cell.colSpan ?? 1) - 1));
      });
      return rects.length > 0 ? { rects, label: "row" } : null;
    }
    if (t.kind === "rect") {
      return { rects: [{ pageIndex: t.pageIndex, x: t.x, y: t.y, width: t.width, height: t.height }], label: t.label ?? "rect" };
    }
    if (t.kind === "sdt") {
      return sdtLayerFor(t.sdtId);
    }
    // field: block-region (Block.fieldId) or inline (CharStyle.fieldId).
    const def = doc.fields?.[t.fieldId];
    const isBlock = containerBlocks(doc, "body").some((b) => b.fieldId === t.fieldId);
    const rects = isBlock
      ? blockLevelFieldRects(t.fieldId)
      : findFieldRanges(doc, t.fieldId).flatMap((r) => selectionRects(tree, { anchor: { blockId: r.blockId, offset: r.start }, focus: { blockId: r.blockId, offset: r.end } }, scope()));
    return rects.length > 0 ? { rects, label: def?.name ?? "field" } : null;
  };
  // Scroll an inspector node into view; move the caret into text targets so the
  // reveal matches clicking there (images/tables/cells just scroll).
  const revealInspector = (t: InspectorTarget): void => {
    if (t.kind === "run") {
      setSelection({ anchor: { blockId: t.blockId, offset: t.start }, focus: { blockId: t.blockId, offset: t.end } });
    } else if (t.kind === "block" && findBlockDeep(doc.blocks, t.blockId)?.kind === "paragraph") {
      setSelection({ anchor: { blockId: t.blockId, offset: 0 }, focus: { blockId: t.blockId, offset: 0 } });
    } else if (t.kind === "cell" || t.kind === "row") {
      const ci = t.kind === "cell" ? t.ci : 0;
      const firstPara = findTableById(doc, t.tableId)?.table.rows[t.ri]?.cells[ci]?.blocks.find((b) => b.kind === "paragraph");
      if (firstPara) setSelection({ anchor: { blockId: firstPara.id, offset: 0 }, focus: { blockId: firstPara.id, offset: 0 } });
    }
    const r = inspectorRectsFor(t)?.rects[0];
    if (r) paint.ensureVisible({ pageIndex: r.pageIndex, x: r.x, y: r.y, height: r.height }, "center");
  };
  const updateInspectorHover = (clientX: number, clientY: number, buttons: number): void => {
    if (!inspectorActive && !probeActive) return;
    const pt = buttons === 0 && !selectedObject ? paint.clientToPage(clientX, clientY) : null;
    const inside = pt !== null && pt.inside;
    // Reverse highlight: emit the block under the pointer.
    if (inspectorActive) {
      const blockId = inside ? hitTest(tree, pt!.pageIndex, pt!.x, pt!.y, scope())?.blockId ?? null : null;
      if (blockId !== lastInspectorHover) { lastInspectorHover = blockId; options.onInspectorHover?.(blockId); }
    }
    // Hit-test probe: emit the resolved page point (position, sdt chain, field, cell).
    if (probeActive) {
      let probe: InspectorProbe | null = null;
      if (inside) {
        const pos = hitTest(tree, pt!.pageIndex, pt!.x, pt!.y, scope()) ?? null;
        const cellHit = hitTestCell(tree, pt!.pageIndex, pt!.x, pt!.y);
        probe = {
          pageIndex: pt!.pageIndex,
          x: Math.round(pt!.x),
          y: Math.round(pt!.y),
          position: pos ? { blockId: pos.blockId, offset: pos.offset } : null,
          sdtChain: pos ? sdtStackAtPosition(doc, pos) : [],
          fieldId: pos ? fieldAtPosition(doc, pos) ?? null : null,
          cell: cellHit ? { tableId: cellHit.tableId, row: cellHit.row, col: cellHit.col } : null,
        };
      }
      const key = probe ? JSON.stringify(probe) : "";
      if (key !== lastProbeKey) { lastProbeKey = key; options.onInspectorProbe?.(probe); }
    }
  };

  /** Block-region field (contiguous top-level blocks sharing Block.fieldId): one
   *  framed box per page spanning the content column. */
  const blockLevelFieldRects = (id: string): Rect[] => {
    const ids = new Set(containerBlocks(doc, "body").filter((b) => b.fieldId === id).map((b) => b.id));
    if (ids.size === 0) return [];
    const byPage = new Map<number, { top: number; bot: number; page: Page }>();
    for (const page of tree.pages) {
      for (const pb of page.blocks) {
        if (!ids.has(pb.blockId)) continue;
        const [t, b] = placedBlockVBounds(pb);
        const cur = byPage.get(page.index);
        if (cur) {
          cur.top = Math.min(cur.top, t);
          cur.bot = Math.max(cur.bot, b);
        } else byPage.set(page.index, { top: t, bot: b, page });
      }
    }
    const rects: Rect[] = [];
    for (const { top, bot, page } of byPage.values()) {
      rects.push({ pageIndex: page.index, x: page.marginPx.left, y: top, width: page.widthPx - page.marginPx.left - page.marginPx.right, height: bot - top });
    }
    return rects;
  };

  /** Word's field highlight: gray field shading + a labelled tab around the field
   *  (inline runs, or a block region) containing the caret. Cleared when it leaves. */
  const updateFieldAdornment = (): void => {
    const focus = selection?.focus;
    const inlineId = focus ? fieldAtPosition(doc, focus) : null;
    const blockFieldId = !inlineId && focus ? blockById(doc, focus.blockId)?.fieldId ?? null : null;
    const id = inlineId ?? blockFieldId;
    const def = id ? doc.fields?.[id] : undefined;
    if (!id || !def) {
      paint.setFieldAdornment(null);
      return;
    }
    const rects = inlineId
      ? findFieldRanges(doc, id).flatMap((r) =>
          selectionRects(
            tree,
            { anchor: { blockId: r.blockId, offset: r.start }, focus: { blockId: r.blockId, offset: r.end } },
            scope(),
          ),
        )
      : blockLevelFieldRects(id);
    paint.setFieldAdornment({ rects, label: def.spec?.type !== "CITATION" ? def.name : itemsOf(def.spec).every((it) => sourcesOf(doc).has(it.tag)) ? say("menus.citation") : say("menus.citationWithoutASource") });
  };

  /** Pixel rects for the active cell selection, normalized to whole merged cells. */
  const cellSelectionRects = (): Rect[] => {
    if (!cellSelection) return [];
    const found = findTableById(doc, cellSelection.tableId);
    if (!found) return [];
    const grid = buildTableGrid(found.table);
    const rect = normalizeRect(grid, {
      r0: cellSelection.anchor.row,
      c0: cellSelection.anchor.col,
      r1: cellSelection.focus.row,
      c1: cellSelection.focus.col,
    });
    return cellRangeRects(tree, cellSelection.tableId, rect.r0, rect.c0, rect.r1, rect.c1);
  };

  // Assigned in the review section below; called from refreshSelectionVisuals.
  let updateCommentAffordance: () => void = () => {};
  let mapCommentDraft: (mapPosition: (p: DocPosition) => DocPosition) => void = () => {};

  const applySelectionVisuals = (): void => {
    updateSdtAdornment();
    updateFieldAdornment();
    // A rectangular cell selection paints filled cell rects and hides the caret;
    // it supersedes any lingering text selection visual.
    if (cellSelection) {
      paint.setSelectionRects(cellSelectionRects());
      paint.setCaret(null);
      return;
    }
    if (!selection) {
      paint.setSelectionRects([]);
      paint.setCaret(null);
      return;
    }
    const caret = caretRect(tree, selection.focus, scope());
    const at = caret && paint.caretToContainer(caret);
    if (at) proxy.moveTo(at.left, at.top, caret.height);
    if (isCollapsed(selection)) {
      paint.setSelectionRects([]);
      paint.setCaret(caret);
    } else {
      paint.setSelectionRects(selectionRects(tree, selection, scope()));
      paint.setCaret(null); // Word hides the caret while a range is selected
    }
  };

  /** Where the caret was when it was last spoken about. */
  let spokenPlace: CaretPlace | null = null;
  const speakCaret = (): void => {
    const focus = selection?.focus ?? null;
    const edges = focus && lineEdges(tree, focus, scope());
    const rect = focus && caretRect(tree, focus, scope());
    const page = rect ? tree.pages[rect.pageIndex] : undefined;
    const marker = focus && focus.blockId !== spokenPlace?.selection?.focus.blockId && blockById(doc, focus.blockId)?.style.list ? page?.blocks.find((b) => b.blockId === focus.blockId)?.marker?.text : undefined;
    const now: CaretPlace = { doc, selection, line: edges ? { start: edges.home.offset, end: edges.end.offset } : null, page: page?.label ?? null, marker };
    const was = spokenPlace;
    spokenPlace = now;
    // Only what the user does here: a collaborator's edit moves the text under the caret too.
    if (!proxy.hasFocus()) return;
    const message = describeCaretMove(was, now);
    // This runs on every repaint of the selection, so nothing new must not silence what was
    // just said.
    if (message !== null || !selection || !isCollapsed(selection)) mirror.caret(message);
  };

  /** What is suggested to go, by paragraph, in the review it was last asked about. */
  let deletions: { review: ReviewLayer; in: Map<string, { start: number; end: number }[]> } | null = null;
  const deletedIn = (blockId: string): { start: number; end: number }[] | undefined => {
    if (deletions?.review !== review) {
      deletions = { review, in: new Map() };
      for (const r of review.suggestions.filter((s) => s.kind === "delete").flatMap(rangesOf)) {
        const range = { start: r.start.offset, end: r.end.offset };
        const others = deletions.in.get(r.start.blockId);
        if (others) others.push(range);
        else deletions.in.set(r.start.blockId, [range]);
      }
    }
    return deletions.in.get(blockId);
  };
  const spelling = createSpelling({
    paragraph: (id) => {
      const [para, deleted] = [blockById(doc, id), deletedIn(id)];
      return para && deleted ? withoutDeleted(para, deleted) : para;
    },
    caret: () => (selection && isCollapsed(selection) ? selection.focus : null),
    repaint: () => paint.invalidatePages(tree.pages.map((p) => p.index)),
    defaultLanguage: () => document.documentElement.lang || navigator.language || "en-US",
  });
  paint.setSpelling((page, seen) => (mode === "view" ? [] : spelling.marks(page, seen)));
  spelling.setOptions(options.spellcheck ?? null);

  const refreshSelectionVisuals = (): void => {
    applySelectionVisuals();
    spelling.caretMoved();
    speakCaret();
    updateCommentAffordance(); // float the comment chip beside a suggest-mode selection
    touch?.update();
  };

  let touch: TouchSelection | null = null;
  /** Does the menu at the text take the place of what is shown there for a mouse? */
  const hasTouchMenu = (): boolean => !!touch?.isByFinger() && options.touch?.menu !== null;

  const notifyChange = (): void => {
    options.onChange?.();
    for (const fn of citationWatchers) fn();
  };

  // ---- remote collaborator presence (live carets) -------------------------
  interface RemotePeer {
    user: UserInfo | undefined;
    color: string;
    selection: PeerSelection | null;
  }
  const remotePeers = new Map<string, RemotePeer>();

  const paintRemoteCarets = (): void => {
    const list: RemoteCaret[] = [];
    for (const [siteId, peer] of remotePeers) {
      if (!peer.selection) continue;
      const label = peer.user ? personName(peer.user) : "";
      const rect = caretAnywhere(tree, peer.selection.focus, scope());
      // A range selection also draws translucent highlight rects (text, table
      // cells, SDT content — anything expressible as a DocSelection).
      const rects = isCollapsed(peer.selection) ? [] : rectsEverywhere(selectionRects)(tree, peer.selection, scope());
      if (rect || rects.length) list.push({ siteId, color: peer.color, label, rect, rects });
    }
    paint.setRemoteCarets(list);
  };

  const heldTyping = options.onUnplaced && createHeldTyping(options.onUnplaced);
  const isSelected = (sel: DocSelection | null): boolean =>
    sel === selection || (!!sel && !!selection && (["anchor", "focus"] as const).every((end) => sel[end].blockId === selection![end].blockId && sel[end].offset === selection![end].offset));
  const setSelection = (next: DocSelection | null): void => {
    if ((transient || kept) && !isSelected(next)) {
      endWord(); // it stays where it was composed
      next = fitSelection(next);
    }
    heldTyping?.end();
    // Word: entering a placeholder control selects its whole content, so the
    // first keystroke replaces the prompt text.
    if (next && isCollapsed(next)) {
      const focus = next.focus;
      const id = sdtAtPosition(doc, focus);
      const props = id ? doc.sdts?.[id] : undefined;
      if (id && props?.placeholder) {
        const r = findSdtRanges(doc, id).find(
          (rr) => rr.blockId === focus.blockId && focus.offset >= rr.start && focus.offset <= rr.end,
        );
        if (r && r.end > r.start) {
          next = {
            anchor: { blockId: r.blockId, offset: r.start },
            focus: { blockId: r.blockId, offset: r.end },
          };
        }
      }
    }
    if (next) next = outsideCitations(doc, next, selection?.focus ?? null);
    selection = next;
    if (next) clickedObject = false;
    cellSelection = null; // a text caret/selection supersedes a cell selection
    pendingStyle = null; // moving the caret drops the pending typing style
    refreshSelectionVisuals();
    mirror.sync(state());
    notifyChange();
    options.onSelectionChange?.(selection);
  };

  /** Scrolls to the caret, or the moving end of what is selected, if it can't be seen. For what
   *  the user does by keyboard; a click or somebody else's edit must not move the page. */
  const followCaret = (): void => {
    if (isTaking) return;
    const caret = selection && caretRect(tree, selection.focus, scope());
    if (caret) paint.ensureVisible(caret, "nearest", options.room);
  };

  /** Page Up and Page Down: what is seen goes on by nearly its height, and the caret with it.
   *  Where there is no text to go to, as between tall pictures, the caret stays behind. */
  const movePage = (dir: 1 | -1, extend: boolean): void => {
    const caret = selection && caretRect(tree, selection.focus, scope());
    const edges = documentEdges(tree, scope());
    if (!selection || !caret || !edges) return;
    const { focus, goalX = caret.x } = selection;
    const moveTo = (to: DocPosition): void => setSelection({ anchor: extend ? selection!.anchor : to, focus: to, goalX });
    const edge = dir === 1 ? edges.end : edges.start;
    if (scope()) { // a header or a text box has no pages
      moveTo(edge);
      return followCaret();
    }
    const placeOf = (at: DocPosition): ReturnType<typeof paint.caretInWindow> => {
      const rect = caretRect(tree, at);
      return rect && paint.caretInWindow(rect);
    };
    const [was, seen] = [placeOf(focus)!, seenOf(container)];
    /** How far something is beyond what can be seen, in the direction of the key. */
    const beyond = (at: { top: number; bottom: number }): number => (dir === 1 ? at.bottom - seen.bottom : seen.top - at.top);
    const [height, room] = [was.bottom - was.top, seen.bottom - seen.top];
    const step = Math.max(height, room - 2 * height);
    // The caret may be out of view, as after pictures: then on from what is seen.
    const isSeen = was.top >= seen.top && was.bottom <= seen.bottom;
    const from = isSeen ? was.top : dir === 1 ? seen.top + height : seen.bottom - 2 * height;
    for (let y = step; y < step + room; y += height) {
      const pt = paint.clientToPage(was.left, from + dir * y);
      const to = pt && hitTest(tree, pt.pageIndex, goalX, pt.y);
      const at = to && placeOf(to);
      if (!at || "noteId" in (locateParagraph(doc, to!.blockId) ?? {})) continue;
      if ((isSeen ? comparePositions(tree, to!, focus) : at.top - from) * dir <= 0) continue;
      if (beyond(at) > room - 2 * height) continue; // something would be passed over
      moveTo(to!);
      scrollAlong(container, Math.max(-room, Math.min(room, at.top - from)));
      return followCaret();
    }
    const page = dir === 1 ? tree.pages.at(-1)! : tree.pages[0]!;
    const y = dir === 1 ? Math.max(0, ...page.blocks.map((b) => b.y + placedHeight(b))) : Math.min(page.heightPx, ...page.blocks.map((b) => b.y));
    const rest = beyond(paint.caretInWindow({ pageIndex: page.index, x: 0, y, height: 0 })!);
    if (rest > 1 && scrollAlong(container, dir * Math.min(step, rest + height))) return;
    const end = placeOf(edge);
    if (end && end.top >= seen.top && end.bottom <= seen.bottom) moveTo(edge);
  };

  /** Set (or clear) the rectangular table-cell selection. Repaints the cell rects
   *  and updates the menu/toolbar context. */
  const setCellSelection = (next: CellSelection | null): void => {
    if (!next && !cellSelection) return;
    cellSelection = next;
    refreshSelectionVisuals();
    mirror.sync(state());
    options.onSelectionChange?.(selection);
  };

  // ---- story mode (header/footer band editing) ----------------------------

  /** What was last laid out. */
  let shown = displayDocument(doc, struckText(review));
  const relayout = (): void => {
    const arrange = reviewDrawing ? undefined : deletedView.of(doc, review);
    tree = engine.layout(doc, undefined, { rawBand: activeStory?.band ?? null, arrange, struck: struckText(review) });
    shown = displayDocument(doc, struckText(review));
    ownTree = arrange || bare ? null : tree;
    paint.setTree(tree);
  };

  /** The pages of the document itself: what suggestions deleted takes room on the screen, but
   *  the page numbers that are stored don't count it. */
  let ownTree: LayoutTree | null = null;
  const ownPages = (): LayoutTree => (ownTree ??= engine.layout(bare ?? doc, undefined, { rawBand: activeStory?.band ?? null, struck: struckText(review) }));

  const setStory = (next: BandScope | null): void => {
    const changingBand = (activeStory?.band ?? null) !== (next?.band ?? null);
    if (!changingBand && activeStory?.pageIndex === next?.pageIndex) return;
    // The band hover affordance is mutually exclusive with an open band (the
    // story-edit dimming/boundary is the affordance then). Hide it here so it
    // never lingers when a band is entered without a subsequent mousemove —
    // e.g. entering via double-click, where the pointer stays put afterward.
    bandHover.hide();
    selectObject(null);
    if (next && !activeStory) savedBodySelection = selection;
    activeStory = next;
    pendingStyle = null;
    const was = doc;
    takeBlank();
    const where = next && (tree.pages[next.pageIndex]?.[`${next.band}Source`] ?? next.band);
    blank = where && mode !== "view" ? blankBand(doc, where) : null;
    putBlank();
    paint.setBandEditMode(next?.band ?? null);
    if (changingBand || doc !== was) relayout(); // the edited band switches between raw and substituted text
    selection = !changingBand ? fitSelection(selection) : next ? null : fitSelection(savedBodySelection);
    refreshSelectionVisuals();
    refreshReviewDecorations();
    refreshDecorations();
    paintRemoteCarets();
    mirror.sync(state());
    if (!next || !blank) return;
    // A section before the last one can have its own, which no edit can reach.
    const shown = tree.pages[next.pageIndex]?.[next.band] ?? [];
    const known = new Set(containerBlocks(doc, blank.where).map((b) => b.id));
    if (shown.some((b) => known.has(b.blockId))) return;
    blank = null;
    if (bare) {
      takeBlank();
      relayout();
      selection = fitSelection(selection);
      refreshSelectionVisuals();
    }
    options.onNotice?.(say(next.band === "header" ? "menus.headerOnlyInWord" : "menus.footerOnlyInWord"));
    if (shown.length === 0) setStory(null);
  };

  /** Whether a paragraph is on any page. */
  const isPlaced = (blockId: string): boolean => scopesOf(tree, blockId).length > 0 || caretRect(tree, { blockId, offset: 0 }) !== null;

  /** Which header, footer or text box a paragraph is in: the one on the page that is being looked at
   *  rather than on the first page that has it. */
  const scopeAt = (blockId: string): GeoScope | undefined => {
    const scopes = scopesOf(tree, blockId);
    return scopes.find((sc) => "band" in sc && sc.band === activeStory?.band && sc.pageIndex === activeStory.pageIndex) ?? scopes[0];
  };

  /** Select a stretch of text wherever it is, entering the header, footer or text box it is in,
   *  and scroll to it. */
  const goTo = (from: DocPosition, to: DocPosition, align?: "center", struck?: string): boolean => {
    if (!isPlaced(from.blockId)) return false;
    const at = scopeAt(from.blockId);
    selectObject(null);
    setStory(at && "band" in at ? at : null);
    activeShapeText = at && "shape" in at ? at.shape : null;
    const chosen = { anchor: from, focus: to };
    if (struck) struckStop = { id: struck, at: chosen };
    setSelection(chosen);
    const rect = caretRect(tree, from, scope());
    if (rect) paint.ensureVisible(rect, align);
    return true;
  };

  /** The comment or suggestion somebody went to last. Several can be at one place. */
  let reviewStop: ReviewStop | null = null;
  /** The comments or suggestions somebody can go to. What happened to a table is noted at the
   *  table, where the caret can't be: those are at the text beside a deleted row, or in a new one. */
  type PlacedStop = ReviewStop & { atTable?: true; struck?: Rect };
  const placedStops = (kind: ReviewKind): PlacedStop[] => {
    const struck = tree.pages.flatMap((page) => (page.struck ?? []).map((b) => ({ id: b.struck!.id, rect: { pageIndex: page.index, x: b.x, y: b.y, width: 0, height: placedHeight(b) } })));
    return reviewStops<PlacedStop>(doc, review, kind, (id) => {
      const rank = struck.findIndex((b) => b.id === id);
      const rect = struck[rank]?.rect;
      const s = review.suggestions.find((x) => x.id === id)?.structural;
      const table = doc.blocks.find((b) => b.id === s?.blockId);
      const cell = ((s && rowPutBy(s.op)) ?? (table?.kind === "table" ? table.rows[0] : undefined))?.cells[0]?.blocks[0]?.id;
      const at = rect ? hitTest(tree, rect.pageIndex, rect.x, rect.y) : cell ? { blockId: cell, offset: 0 } : null;
      return at && { id, start: at, end: at, rank, atTable: true, ...(rect ? { struck: rect } : {}) };
    }).filter((s) => isPlaced(s.start.blockId));
  };
  const goToStop = (stop: PlacedStop): void => {
    if (!goTo(stop.start, stop.end, "center", stop.atTable && stop.id)) return;
    if (!stop.atTable) reviewStop = stop;
    if (stop.struck) paint.ensureVisible(stop.struck, "center");
  };
  /** The suggestion whose deleted text or row was clicked or gone to, and the selection that this made. */
  let struckStop: { id: string; at: DocSelection } | null = null;
  /** Its id, while it is still what is selected. */
  const currentStop = (): string | null => {
    if (struckStop && selection === struckStop.at && review.suggestions.some((s) => s.id === struckStop!.id)) return struckStop.id;
    const at = reviewStop && [...review.suggestions, ...review.threads].find((x) => x.id === reviewStop!.id)?.anchor;
    const same = (a: DocPosition, b: DocPosition): boolean => a.blockId === b.blockId && a.offset === b.offset;
    return at && selection && same(at.start, selection.anchor) && same(at.end, selection.focus) ? reviewStop!.id : null;
  };
  const goToReview = (kind: ReviewKind, direction: 1 | -1): void => {
    const range = orderedSelectionRange();
    const stops = placedStops(kind);
    const current = stops.find((s) => s.id === currentStop());
    const next = nextReviewStop(doc, stops, current?.id ?? (direction > 0 ? range?.end : range?.start) ?? null, direction);
    if (next) goToStop(next);
  };
  const settleSuggestion = (accept: boolean): void => {
    if (mode === "view") return;
    const here = review.suggestions.find((s) => s.id === currentStop())?.id ?? suggestionAtCaret()?.id;
    if (!here) return goToReview("suggestion", 1);
    const next = nextReviewStop(doc, placedStops("suggestion"), here, 1)?.id;
    commitResolution(() => (accept ? acceptSuggestion : rejectSuggestion)(doc, review, here));
    const after = placedStops("suggestion").find((s) => s.id === next);
    if (after) goToStop(after);
  };

  // ---- object selection (images): frame, resize, alignment, delete --------

  let selectedObject: string | null = null;
  // F5 multi-select (issue #244): additional drawing-shape ids selected alongside
  // the primary `selectedObject`, for group authoring. Only shapes participate. The
  // primary keeps the resize/rotate frame; the co-selected shapes get a lightweight
  // dashed outline (below). Cleared by any single (non-modifier) selection.
  let coSelected: string[] = [];
  // Crop session baseline: the image's crop when crop mode was entered (to revert
  // the live transient preview on exit) + whether any live preview was written.
  const cropOrigin = { crop: null as NonNullable<ImageBlock["crop"]> | null, previewed: false };

  // Dashed-outline overlay for co-selected shapes — a reused pool of absolutely
  // positioned divs pinned onto the page elements (mirrors the object frame's
  // page-element + zoom positioning). No handles: only the primary shape is resized.
  const coSelectOverlay: HTMLDivElement[] = [];
  const refreshMultiSelectOverlay = (): void => {
    for (const d of coSelectOverlay) d.style.display = "none";
    coSelected.forEach((id, i) => {
      const rect = objectRect(objects(), id);
      if (!rect) return;
      const host = paint.getPageElement(rect.pageIndex);
      if (!host) return;
      let d = coSelectOverlay[i];
      if (!d) {
        d = document.createElement("div");
        d.style.cssText =
          "position:absolute;box-sizing:border-box;pointer-events:none;z-index:2;" +
          "border:2px dashed #1a73e8;background:rgba(26,115,232,0.06);";
        coSelectOverlay[i] = d;
      }
      if (d.parentElement !== host) host.appendChild(d);
      const z = paint.getZoom();
      d.style.left = `${rect.x * z - 2}px`;
      d.style.top = `${rect.y * z - 2}px`;
      d.style.width = `${rect.width * z + 4}px`;
      d.style.height = `${rect.height * z + 4}px`;
      d.style.display = "block";
    });
  };

  const contentWidth = (): number =>
    doc.section.pageWidthPx - doc.section.marginPx.left - doc.section.marginPx.right;

  const objectFrame = createObjectFrame({
    getPageElement: (i) => paint.getPageElement(i),
    getZoom: () => paint.getZoom(),
    // The whole drag previews in the DOM overlay (objectController paints a scaled
    // ghost) — no per-frame model ops or relayout. The model is mutated ONCE here,
    // on mouseup, as a single undoable op.
    onResizeCommit: (w, h) => {
      if (!selectedObject) return;
      // Equations scale uniformly: turn the drag's target box into a new scale
      // relative to the current (already-scaled) rect, favouring whichever axis
      // the user dragged further. Images take the raw width/height.
      const eq = locateEquation(doc, selectedObject)?.block;
      if (eq) {
        const rect = objectRect(objects(), selectedObject);
        if (!rect || rect.width <= 0 || rect.height <= 0) return;
        const ratio = Math.abs(w - rect.width) >= Math.abs(h - rect.height) ? w / rect.width : h / rect.height;
        dispatch(setEquationScaleCmd(selectedObject, (eq.scale ?? 1) * ratio));
        return;
      }
      // Shapes take the raw drag box on their widthPx/heightPx (like an image).
      if (locateShape(doc, selectedObject)) {
        dispatch(setShapeProps(selectedObject, { widthPx: w, heightPx: h }));
        return;
      }
      dispatch(setImageProps(selectedObject, { widthPx: w, heightPx: h }));
    },
    // Rotate-handle drag: previews via a CSS transform on the frame (no model op),
    // commits ONCE here on pointer-up. Shapes and images only (0 clears the field).
    onRotateCommit: (deg) => {
      if (!selectedObject) return;
      const rotation = deg === 0 ? null : deg;
      const shp = locateShape(doc, selectedObject)?.block;
      if (shp) {
        dispatch(setShapeProps(selectedObject, { rotation }));
        mirror.announce(describeShapeRotated(shp, deg)); // E4: speak the new angle
        return;
      }
      if (locateImage(doc, selectedObject)) {
        dispatch(setImageProps(selectedObject, { rotation }));
      }
    },
    // Live crop preview: each crop-handle release writes the crop field as a
    // TRANSIENT op (outside undo). exitCropMode reverts it and commits once.
    onCropPreview: (crop) => {
      if (!selectedObject) return;
      cropOrigin.previewed = true;
      dispatch(setImageCropCmd(selectedObject, crop, "transient"));
    },
  });

  const refreshObjectFrame = (): void => {
    if (!selectedObject) {
      if (objectFrame.isCropping()) exitCropMode(false); // selection gone — drop crop, no commit
      objectFrame.hide();
      return;
    }
    const rect = objectRect(objects(), selectedObject);
    if (!rect) {
      if (objectFrame.isCropping()) exitCropMode(false);
      selectedObject = null;
      objectFrame.hide();
      return;
    }
    // Crop mode owns the overlay: re-pin it to the (possibly reflowed/zoomed) rect
    // instead of the resize frame. The live crop window survives the rescale.
    if (objectFrame.isCropping()) {
      objectFrame.refreshCrop(rect);
      return;
    }
    // locateImage (not doc.blocks) so in-cell images resolve too — needed for both
    // the anchor check and the ghost bitmap src.
    const img = locateImage(doc, selectedObject)?.image;
    if (img) {
      // Anchored (out-of-flow) images may bleed past the margins, so they resize up
      // to the full page width; in-flow images stay within the content box.
      const maxW = img.anchor ? doc.section.pageWidthPx : contentWidth();
      // In-flow images re-align on resize (the engine re-centers/right-aligns from
      // remaining slack), so the ghost must hold the same edge fixed; anchored
      // images are offset-positioned and keep their left edge.
      const anchor = img.anchor ? "left" : img.align;
      objectFrame.show(rect, maxW, img.src, anchor, true, true, img.rotation ?? 0);
      objectFrame.setAccessibleName(null); // shape-scoped naming only (E4)
      return;
    }
    // Display equations resize too (uniform scale) — same 8-handle frame, but no
    // bitmap ghost (there's no source image; the blue frame + start outline track
    // the drag). Hold the edge the equation's alignment keeps fixed so the frame
    // follows the reflow the way an image's does.
    const eq = locateEquation(doc, selectedObject)?.block;
    if (eq) {
      const anchor = eq.align === "right" ? "right" : eq.align === "left" ? "left" : "center";
      objectFrame.show(rect, contentWidth(), undefined, anchor, true);
      objectFrame.setAccessibleName(null);
      return;
    }
    // Drawing shapes resize like images (raw width/height, no aspect lock) — the
    // 8-handle frame with no bitmap ghost, holding the edge their align keeps fixed.
    // Anchored (out-of-flow) shapes may bleed past the margins, so they resize up to
    // the full page width and keep their left edge (offset-positioned).
    const shp = locateShape(doc, selectedObject)?.block;
    if (shp) {
      const maxW = shp.anchor ? doc.section.pageWidthPx : contentWidth();
      const anchor = shp.anchor ? "left" : shp.align;
      objectFrame.show(rect, maxW, undefined, anchor, true, true, shp.rotation ?? 0);
      // E4: give the selection frame the shape's accessible name (preset + text) so
      // it's a named node in the a11y tree, not an anonymous box.
      objectFrame.setAccessibleName(shapeAccessibleName(shp));
      return;
    }
    // Any other selectable object (e.g. a custom block) is selectable but NOT
    // resizable — a plain selection box with no handles.
    objectFrame.show(rect, contentWidth(), undefined, "left", false);
    objectFrame.setAccessibleName(null);
  };

  /** Is the current object selection an image (vs an equation / other block)? */
  const selectedIsImage = (): boolean => !!selectedObject && locateImage(doc, selectedObject) !== null;

  /** Is the current object selection a drawing shape? */
  const selectedIsShape = (): boolean => !!selectedObject && locateShape(doc, selectedObject) !== null;

  /** Delete the selected object(s) and clear the selection. With an F5 multi-select
   *  active, EVERY selected shape is deleted (not just the primary). */
  const deleteSelectedObjectInternal = (): void => {
    if (!selectedObject) return;
    // Snapshot the full selection before clearing it (selectObject wipes both sets).
    const ids = allSelectedObjectIds();
    selectObject(null);
    // In one step for Undo.
    dispatch((from) => {
      let now = from;
      let all = null as Transaction | null;
      for (const id of ids) {
        const trn = (locateImage(now.doc, id) ? deleteImage(id) : removeBlockObject(id))(now);
        if (!trn) continue;
        now = { ...now, doc: trn.ops.reduce((d, op) => applyOp(d, op).doc, now.doc), selection: trn.selectionAfter };
        all = { ...trn, ops: [...(all?.ops ?? []), ...trn.ops] };
      }
      return all;
    });
  };
  /** The place behind the selected object, or before it: what is pasted there replaces nothing. */
  const besideObject = (id: string): DocPosition | null => {
    const where = containerOf(doc, id)?.where;
    const lists = where ? [containerBlocks(doc, where)] : doc.blocks.flatMap((b) => (b.kind === "table" ? b.rows.flatMap((r) => r.cells.map((c) => c.blocks)) : []));
    const blocks = lists.find((all) => all.some((b) => b.id === id)) ?? [];
    const i = blocks.findIndex((b) => b.id === id);
    const start = (b: Block | undefined): DocPosition[] => (b?.kind === "paragraph" ? [{ blockId: b.id, offset: 0 }] : []);
    const end = (b: Block | undefined): DocPosition[] => (b?.kind === "paragraph" ? [{ blockId: b.id, offset: textOfRuns(b.runs).length }] : []);
    return [start(blocks[i + 1]), end(blocks[i - 1]), ...blocks.slice(i + 1).map(start), ...blocks.slice(0, Math.max(i, 0)).reverse().map(end)].flat()[0] ?? null;
  };

  /** Set the PRIMARY object selection (the one bearing the resize/rotate frame)
   *  WITHOUT touching the F5 multi-select set — the shared core of `selectObject`
   *  and the multi-select toggle. */
  const setPrimaryObject = (blockId: string | null): void => {
    // View-only: never raise the image frame (resize handles) — clearing (null)
    // still runs so any stale frame can be torn down. The text that was selected isn't any
    // more, or a comment would go there instead of to what was clicked.
    if (readonly && blockId !== null) {
      clickedObject = true;
      if (!selection) return;
      selection = null;
      refreshSelectionVisuals();
      return notifyChange();
    }
    // Changing the object selection ends any crop in progress (committing it).
    if (objectFrame.isCropping() && blockId !== selectedObject) exitCropMode(true);
    if (blockId === selectedObject) {
      if (blockId) refreshObjectFrame();
      return;
    }
    // Selecting a (different) object leaves any text-box editing session.
    if (blockId !== activeShapeText) activeShapeText = null;
    selectedObject = blockId;
    if (blockId) selection = null; // object selection replaces the text selection (Word)
    // Always refresh: selecting an image raises its control chrome (if any), and
    // deselecting must tear that chrome back down (recomputed from the caret, which
    // may be null). Previously only the select path refreshed.
    refreshSelectionVisuals();
    refreshObjectFrame();
    // E4: speak the newly-selected shape (label + text) into the a11y live region —
    // shapes are canvas-painted and otherwise announce nothing to a screen reader.
    if (blockId) {
      const shp = locateShape(doc, blockId)?.block;
      if (shp) mirror.announce(describeShapeSelected(shp));
      const img = locateImage(doc, blockId)?.image;
      if (img) mirror.announce(imageName(img));
    }
    notifyChange(); // object selection drives the floating image toolbar
  };

  /** Keyboard object-focus cycle (E3): move the object selection to the next (or
   *  previous, `backward`) selectable object — image / shape / equation / custom —
   *  in document order, wrapping. With nothing selected it enters the cycle at the
   *  first (or last) object. Scrolls the target into view. Returns false (a no-op)
   *  only when the document has no selectable objects. */
  const cycleObjectFocus = (backward: boolean): boolean => {
    if (readonly) return false;
    const ids = listSelectableObjects(objects());
    if (ids.length === 0) return false;
    const cur = selectedObject ? ids.indexOf(selectedObject) : -1;
    // From an unselected state, forward starts at 0 and backward at the last object;
    // from a selected object, step one with wraparound.
    const next =
      cur < 0 ? (backward ? ids.length - 1 : 0) : (cur + (backward ? -1 : 1) + ids.length) % ids.length;
    const id = ids[next]!;
    selectObject(id);
    const rect = objectRect(objects(), id);
    if (rect) paint.ensureVisible(rect, "center");
    return true;
  };

  // Debounced move announcement for the arrow-nudge (E2). A held arrow fires
  // `nudgeSelectedObject` on every keypress; announcing each step would flood the
  // aria-live region, so the announcement is coalesced to a single utterance ~250ms
  // after the burst settles — the final resting position is spoken once. (The
  // drag-COMMIT announce in `applyObjectMove` already fires once and is untouched.)
  let nudgeAnnounceTimer: ReturnType<typeof setTimeout> | null = null;
  const announceNudgeDebounced = (message: string): void => {
    if (nudgeAnnounceTimer) clearTimeout(nudgeAnnounceTimer);
    nudgeAnnounceTimer = setTimeout(() => {
      nudgeAnnounceTimer = null;
      mirror.announce(message);
    }, 250);
  };

  /** Arrow-key nudge (E2): move the selected ANCHORED shape by `dxPx`/`dyPx`
   *  (1px, or 10px with Shift — the caller decides), clamping so the box stays on
   *  its page bar a small overhang. Returns true when the selection is a nudgeable
   *  anchored shape (so the key is consumed even at the clamp edge), false so the
   *  arrow falls through to text navigation otherwise. */
  const nudgeSelectedObject = (dxPx: number, dyPx: number): boolean => {
    if (readonly || !selectedObject) return false;
    const shp = locateShape(doc, selectedObject)?.block;
    if (!shp?.anchor) return false; // only anchored shapes move (moveAnchoredShape no-ops otherwise)
    const rect = objectRect(objects(), selectedObject);
    if (!rect) return false;
    const page = tree.pages[rect.pageIndex];
    const pageW = page?.widthPx ?? doc.section.pageWidthPx;
    const pageH = page?.heightPx ?? doc.section.pageHeightPx;
    const OVERHANG = 24; // how far past a page edge a shape may be nudged before it's pinned
    const clampAxis = (pos: number, size: number, extent: number): number =>
      Math.max(-OVERHANG, Math.min(extent - size + OVERHANG, pos));
    // Clamp the resulting page position, then apply the achievable delta to the
    // anchor offset (offset px and page px share a scale, so the delta transfers 1:1).
    const appliedDx = clampAxis(rect.x + dxPx, rect.width, pageW) - rect.x;
    const appliedDy = clampAxis(rect.y + dyPx, rect.height, pageH) - rect.y;
    if (appliedDx === 0 && appliedDy === 0) return true; // pinned at the edge — consumed, no move
    const nx = shp.anchor.offsetXPx + appliedDx;
    const ny = shp.anchor.offsetYPx + appliedDy;
    dispatch(moveAnchoredShape(selectedObject, nx, ny, "command"));
    announceNudgeDebounced(describeShapeMoved(shp, nx, ny)); // coalesce a held-arrow burst
    return true;
  };

  const selectObject = (blockId: string | null): void => {
    // A plain (non-modifier) selection collapses any F5 multi-select to this object.
    if (coSelected.length) {
      coSelected = [];
      refreshMultiSelectOverlay();
    }
    setPrimaryObject(blockId);
  };

  /** Every object currently selected (primary + F5 co-selected), primary last so it
   *  stays the handle-bearing one. */
  const allSelectedObjectIds = (): string[] =>
    selectedObject ? [...coSelected, selectedObject] : [...coSelected];

  /** The selected DRAWING SHAPES (the group-authoring candidates). */
  const selectedShapeIds = (): string[] => allSelectedObjectIds().filter((id) => !!locateShape(doc, id));

  /** ≥2 shapes selected ⇒ "Group" is offered. */
  const canGroupSelection = (): boolean => selectedShapeIds().length >= 2;

  /** The primary selection is a group container ⇒ "Ungroup" is offered. */
  const selectedIsGroup = (): boolean => !!selectedObject && !!locateShape(doc, selectedObject)?.block.group;

  /** Add/remove a drawing shape to/from the F5 multi-select (Shift/Ctrl-click). A
   *  non-shape object falls back to a plain single selection. The most-recently
   *  toggled shape becomes the primary (keeps the resize/rotate frame). */
  const toggleObjectSelection = (blockId: string): void => {
    if (!locateShape(doc, blockId)) {
      selectObject(blockId);
      return;
    }
    const selected = new Set(allSelectedObjectIds());
    if (selected.has(blockId)) {
      // Deselect it. If it was the primary, promote a co-selected shape (if any).
      if (blockId === selectedObject) {
        const promote = coSelected[coSelected.length - 1] ?? null;
        coSelected = coSelected.filter((x) => x !== promote);
        setPrimaryObject(promote);
      } else {
        coSelected = coSelected.filter((x) => x !== blockId);
      }
    } else {
      // Add it as the new primary; demote the current primary into the co-selected set.
      if (selectedObject && locateShape(doc, selectedObject)) coSelected = [...coSelected, selectedObject];
      setPrimaryObject(blockId);
    }
    refreshMultiSelectOverlay();
    notifyChange();
  };

  /** Group the selected shapes into one {@link ShapeGroup} container (F5). Resolves
   *  each shape's current page rect from layout (in-flow shapes have no stored
   *  absolute position), mints the group id, dispatches, and selects the new group. */
  const groupSelectedShapes = (): void => {
    if (readonly) return;
    const ids = selectedShapeIds();
    if (ids.length < 2) return;
    const rects = ids.map((id) => ({ id, rect: objectRect(objects(), id) }));
    if (rects.some((r) => !r.rect)) return;
    // Grouping is only meaningful within one page's coordinate space.
    const page = rects[0]!.rect!.pageIndex;
    if (rects.some((r) => r.rect!.pageIndex !== page)) return;
    const members = rects.map((r) => ({ blockId: r.id, xPx: r.rect!.x, yPx: r.rect!.y }));
    const groupId = freshId();
    coSelected = [];
    refreshMultiSelectOverlay();
    dispatch(groupShapes(members, groupId));
    // Only select the group if it actually materialized (the command no-ops when a
    // guard fails, e.g. a member isn't a top-level body shape).
    if (locateShape(doc, groupId)) selectObject(groupId);
  };

  /** Ungroup the selected group container back into its child shapes (F5). */
  const ungroupSelectedShape = (): void => {
    if (readonly || !selectedObject) return;
    if (!locateShape(doc, selectedObject)?.block.group) return;
    const rect = objectRect(objects(), selectedObject);
    if (!rect) return;
    dispatch(ungroupShape(selectedObject, rect.x, rect.y));
    selectObject(null);
  };

  // ---- shape text box editing (issue #219) --------------------------------
  // A drawing shape's text body is a nested paragraph sub-flow (wps:txbx). The
  // caret enters it on double-click / Enter and edits it exactly like body text
  // (the content ops locate the paragraph through its ParaLocation), with every
  // geometry query scoped to the box (see `scope()` / ShapeScope). Escape pops
  // back to selecting the shape object; a click outside the box commits.
  const shapeHasEditableText = (shapeId: string): boolean => {
    // ONLY a TOP-LEVEL shape's text box is editable: a text box nested inside a
    // table cell is not in the locatable paragraph space and has no caret-geometry
    // scope, so double-click / Enter must refuse it (it stays read-only). #219.
    const loc = locateShape(doc, shapeId);
    return loc?.kind === "top" && !!loc.block.text && loc.block.text.blocks.length > 0;
  };

  const enterShapeText = (shapeId: string, pos: DocPosition): boolean => {
    if (mode === "view") return false; // editing-only
    if (!shapeHasEditableText(shapeId) || onlyInText("typingInBox")) return false;
    selectObject(null); // leave object mode (also clears any prior text-box session)
    activeShapeText = shapeId; // set BEFORE the selection so caret geometry scopes correctly
    setSelection({ anchor: pos, focus: pos });
    proxy.focus();
    return true;
  };

  const exitShapeText = (toObject: boolean): void => {
    const shapeId = activeShapeText;
    if (!shapeId) return;
    activeShapeText = null;
    if (toObject) {
      selection = null;
      selectObject(shapeId); // Escape pops back to the shape as a selected object
    } else {
      refreshSelectionVisuals(); // click-away: the caller sets the new body caret next
    }
  };

  /** Enter the currently-selected shape's text box (Enter on a selected shape).
   *  Returns the REAL outcome — false for a non-shape, a shape without text, or a
   *  cell-nested text box (which enterShapeText refuses) — so the caller only
   *  consumes the key when the caret actually moved into a box. */
  const enterSelectedShapeText = (): boolean => {
    if (!selectedObject) return false;
    const loc = locateShape(doc, selectedObject);
    const first = loc?.kind === "top" ? loc.block.text?.blocks[0] : undefined;
    if (!first) return false;
    return enterShapeText(selectedObject, { blockId: first.id, offset: 0 });
  };

  /** Start authoring text on a TOP-LEVEL, text-less shape: create an empty text
   *  body then drop the caret inside it — the "Add text" gesture (double-click, the
   *  right-click menu, and the shape toolbar). A shape that already carries a body
   *  is just entered. Returns false (and does nothing) for a cell-nested shape —
   *  its text box stays read-only (#219/#230) — or a non-shape / view mode. #235. */
  const startShapeText = (shapeId: string): boolean => {
    if (mode === "view") return false;
    const loc = locateShape(doc, shapeId);
    if (loc?.kind !== "top" || activeStory) return false; // top-level only
    const existing = loc.block.text?.blocks[0];
    if (existing) return enterShapeText(shapeId, { blockId: existing.id, offset: 0 });
    const paraId = freshId();
    dispatch(addShapeText(shapeId, paraId)); // seeds one empty paragraph
    return enterShapeText(shapeId, { blockId: paraId, offset: 0 });
  };

  /** Insert a text box at the caret and immediately enter its (empty) body — the
   *  Insert → Shapes → Text Box ribbon entry. Mints the shape + first-paragraph ids
   *  up front so the caret lands inside deterministically after the insert. #235. */
  /** What is inserted while an object is selected goes behind it. */
  const leaveObject = (): void => {
    if (selectedObject) dispatch(caretBehindObject(selectedObject));
  };

  const insertTextBoxAndEdit = (): void => {
    if (mode === "view" || onlyInText("textBox")) return;
    leaveObject();
    const shapeId = freshId();
    const paraId = freshId();
    dispatch(insertTextBoxCmd(shapeId, paraId));
    // The insert only commits when the caret is a collapsed top-level position;
    // enter the body only if the shape actually landed.
    if (locateShape(doc, shapeId)) enterShapeText(shapeId, { blockId: paraId, offset: 0 });
  };

  /** Insert a drawing shape at the caret, then SELECT and REVEAL it so its resize
   *  handles and floating toolbar are armed immediately (A1 — Word selects a shape
   *  the moment it's inserted; before this, insert left `getSelectedShape()` null
   *  and the viewport unmoved, so it read as "nothing happened"). The insert only
   *  commits at a collapsed top-level caret (and A2-redirects out of a field/TOC/SDT),
   *  so select only when the shape actually landed. */
  const insertShapeAndSelect = (preset: ShapePreset): void => {
    if (mode === "view") return;
    leaveObject();
    const shapeId = freshId();
    dispatch(insertShapeCmd(preset, shapeId));
    if (!locateShape(doc, shapeId)) return;
    selectObject(shapeId);
    const rect = objectRect(objects(), shapeId);
    if (rect) paint.ensureVisible(rect, "center");
    proxy.focus(); // arm keyboard (Delete / Escape / Enter-to-edit) on the new object
  };

  // ---- image crop mode -----------------------------------------------------
  // Enter: drag the 8 crop handles to set the visible window. Each handle release
  // writes the crop field LIVE via a transient op (so the model tracks the crop as
  // the user works, mirroring the drag-to-resize-row-height protocol #79); exit
  // (Esc / click-away / a new selection) reverts the transient preview and commits
  // the final insets as ONE undoable op. Crop is editing-only, session/UI state.
  const enterCropMode = (imgId: string): void => {
    if (mode === "view") return; // editing-only; gate on the LIVE mode, not frozen readonly
    selectObject(imgId);
    const rect = objectRect(objects(), imgId);
    const img = locateImage(doc, imgId)?.image;
    if (!rect || !img) return;
    cropOrigin.crop = img.crop ?? null; // the session baseline to revert the preview to
    cropOrigin.previewed = false;
    objectFrame.beginCrop(rect, img.src, img.crop ?? null);
    notifyChange(); // refresh the context-menu "Crop"/"Reset Crop" state
  };

  const cropEq = (a: ImageBlock["crop"] | null, b: ImageBlock["crop"] | null): boolean => {
    if (!a || !b) return !a === !b; // both absent → equal; one absent → differ
    return a.left === b.left && a.top === b.top && a.right === b.right && a.bottom === b.bottom;
  };

  const exitCropMode = (commit: boolean): void => {
    if (!objectFrame.isCropping()) return;
    const id = selectedObject;
    const next = objectFrame.endCrop(); // hides the overlay; null = clear the crop
    const previewed = cropOrigin.previewed;
    cropOrigin.previewed = false;
    // Roll the live transient preview back to the session baseline so the committed
    // op below (or the cancel) is the only entry on the undo stack.
    if (previewed && id) dispatch(setImageCropCmd(id, cropOrigin.crop, "transient"));
    if (commit && id && !cropEq(cropOrigin.crop, next)) dispatch(setImageCropCmd(id, next));
    else refreshObjectFrame(); // no net change → repaint the resize frame ourselves
  };

  // ---- table column-boundary drag ------------------------------------------

  const startColumnDrag = (hit: ColumnBoundaryHit, ev: MouseEvent): void => {
    const table = tableById(doc, hit.tableId);
    if (!table) return;
    // Manual column resize cancels autofit (Word): pin the table to fixed widths.
    // Freeze the CURRENTLY RENDERED column proportions (solved from content), not
    // effectiveFractions() — that returns the stale colFractions snapshot (an equal
    // split when absent), which would snap the columns before the drag.
    let base: number[];
    if (table.widthMode && table.widthMode !== "fixed") {
      const total = hit.colWidths.reduce((s, w) => s + w, 0) || 1;
      base = hit.colWidths.map((w) => w / total);
      dispatch(setTableWidthModeCmd(hit.tableId, "fixed", base));
    } else {
      base = effectiveFractions(table);
    }
    const minFrac = 24 / hit.tableWidth; // columns never shrink below 24px
    const startX = ev.clientX;
    let lastFractions = base;

    const fractionsFor = (e: MouseEvent): number[] => {
      // Under bidiVisual the grid is mirrored, so model column boundaryIndex sits
      // to the RIGHT of boundaryIndex+1 on screen: a rightward drag must shrink the
      // left-of-boundary model column (boundaryIndex), i.e. flip the delta sign.
      const df = ((e.clientX - startX) / hit.tableWidth) * (hit.bidiVisual ? -1 : 1);
      const f = base.slice();
      const a = hit.boundaryIndex;
      const b = a + 1;
      const shift = Math.max(-(f[a]! - minFrac), Math.min(f[b]! - minFrac, df));
      f[a] = f[a]! + shift;
      f[b] = f[b]! - shift;
      return f;
    };

    // Coalesce preview relayouts to one per animation frame: each transient op runs
    // a full relayout, and mousemove fires faster than a big table re-measures, so
    // dispatching per event backs up a queue and the boundary lags the cursor (same
    // backlog as image resize). Keep only the latest fractions per frame.
    let pendingFractions: number[] | null = null;
    let moveRaf = 0;
    const flushMove = (): void => {
      moveRaf = 0;
      if (pendingFractions) dispatch(setTableColFractionsCmd(hit.tableId, pendingFractions, "transient"));
      pendingFractions = null;
    };
    const onMove = (e: MouseEvent): void => {
      lastFractions = fractionsFor(e);
      pendingFractions = lastFractions;
      if (!moveRaf) moveRaf = requestAnimationFrame(flushMove);
    };
    const onUp = (e: MouseEvent): void => {
      window.removeEventListener("mousemove", onMove);
      window.removeEventListener("mouseup", onUp);
      if (moveRaf) cancelAnimationFrame(moveRaf); // drop any queued preview
      moveRaf = 0;
      pendingFractions = null;
      lastFractions = fractionsFor(e);
      // Revert preview, commit one undoable op.
      dispatch(setTableColFractionsCmd(hit.tableId, base, "transient"));
      dispatch(setTableColFractionsCmd(hit.tableId, lastFractions));
    };
    window.addEventListener("mousemove", onMove);
    window.addEventListener("mouseup", onUp);
  };

  // ---- table row-boundary drag ---------------------------------------------

  const startRowDrag = (hit: RowBoundaryHit, ev: MouseEvent): void => {
    const table = tableById(doc, hit.tableId);
    if (!table) return;
    const row = table.rows[hit.rowIndex];
    if (!row) return;
    // Preserve an existing rule ("exact" stays exact); a fresh drag defaults to
    // "atLeast" (#76), where layout still floors the row at its content height.
    const oldHeight = row.props?.height ?? null;
    const rule: "atLeast" | "exact" = oldHeight?.rule ?? "atLeast";
    // The rendered height (doc px), without the margins that aren't in the height of a row.
    const { top, bottom } = rowMargins(table)[hit.rowIndex]!;
    const baseHeight = hit.y - hit.rowTop - bottom - (rule === "exact" ? 0 : top);
    const startY = ev.clientY;
    const zoom = paint.getZoom() || 1; // client px → doc px (zoom-correct, unlike a raw delta)
    const MIN_ROW_PX = 4;

    const heightFor = (e: MouseEvent): NonNullable<typeof oldHeight> => ({
      value: Math.max(MIN_ROW_PX, Math.round(baseHeight + (e.clientY - startY) / zoom)),
      rule,
    });
    const baseValue = heightFor(ev).value; // committed value at zero drag (rounded)

    // Coalesce preview relayouts to one per frame (a tall table re-measures slower
    // than mousemove fires) — mirrors the column drag's RAF throttle.
    let pendingHeight: NonNullable<typeof oldHeight> | null = null;
    let moveRaf = 0;
    let moved = false; // a plain click on the grip must not write a no-op height
    let lastHeight = heightFor(ev);
    const flushMove = (): void => {
      moveRaf = 0;
      if (pendingHeight) dispatch(setRowHeightCmd(hit.tableId, hit.rowIndex, pendingHeight, "transient"));
      pendingHeight = null;
    };
    const onMove = (e: MouseEvent): void => {
      moved = true;
      lastHeight = heightFor(e);
      pendingHeight = lastHeight;
      if (!moveRaf) moveRaf = requestAnimationFrame(flushMove);
    };
    const onUp = (e: MouseEvent): void => {
      window.removeEventListener("mousemove", onMove);
      window.removeEventListener("mouseup", onUp);
      if (moveRaf) cancelAnimationFrame(moveRaf); // drop any queued preview
      moveRaf = 0;
      pendingHeight = null;
      if (!moved) return; // click without a drag — leave the row height untouched
      lastHeight = heightFor(e);
      // A tiny drag that rounds back to the starting height is a no-op: don't
      // materialize a new height (when there was none) or add an empty undo step.
      const unchanged =
        (oldHeight?.rule ?? "atLeast") === lastHeight.rule &&
        (oldHeight?.value ?? baseValue) === lastHeight.value;
      if (unchanged) {
        // A preview frame may still show another height.
        dispatch(setRowHeightCmd(hit.tableId, hit.rowIndex, oldHeight, "transient"));
        return;
      }
      // Revert preview to the prior height, then commit one undoable op.
      dispatch(setRowHeightCmd(hit.tableId, hit.rowIndex, oldHeight, "transient"));
      dispatch(setRowHeightCmd(hit.tableId, hit.rowIndex, lastHeight));
    };
    window.addEventListener("mousemove", onMove);
    window.addEventListener("mouseup", onUp);
  };

  // ---- Tab ------------------------------------------------------------------

  const onTab = (backward: boolean, character: boolean): boolean => {
    if (!selection) return false;
    if (heldTyping?.takes(backward ? "" : "\t")) return true;
    if (!character && tabInTable(backward)) return true;
    if (mode === "view") return false;
    const { anchor, focus } = selection;
    // What asks for a text, or is chosen from a list, isn't filled in with a tab.
    const field = isCollapsed(selection) && besideFormChoice(doc, focus) ? null : sdtAtCaret()?.props;
    if (field && (field.placeholder || field.lockContent || field.type === "dropDown" || field.type === "checkbox")) return true;
    if (selectedFormField({ doc, selection })) return true;
    const block = blockById(doc, focus.blockId);
    const atStart = isCollapsed(selection) && focus.offset === 0 && !!block && (backward || !!block.style.list || textOfRuns(block.runs).length > 0);
    if (!character && (atStart || anchor.blockId !== focus.blockId || isParagraphSelected({ doc, selection }))) dispatch(tabIndent(backward ? -1 : 1));
    else if (!backward) dispatch(insertText("\t"));
    return true;
  };

  /** From cell to cell. */
  const tabInTable = (backward: boolean): boolean => {
    const loc = selection && locateParagraph(doc, selection.focus.blockId);
    if (loc?.kind !== "cell") return false;
    const table = containerListOf(doc, loc.where)[loc.bi] as TableBlock;
    const flat: { ri: number; ci: number }[] = [];
    table.rows.forEach((row, ri) => row.cells.forEach((_, ci) => flat.push({ ri, ci })));
    const pos = flat.findIndex((c) => c.ri === loc.ri && c.ci === loc.ci);
    const target = pos + (backward ? -1 : 1);
    if (target < 0) return true; // Shift+Tab in the first cell: stay (Word)
    if (target >= flat.length) {
      // Tab in the last cell appends a row and moves to its first cell (Word behavior).
      dispatch(insertTableRowCmd("below", "start"));
      return true;
    }
    const cell = table.rows[flat[target]!.ri]!.cells[flat[target]!.ci]!;
    const paras = cell.blocks.filter((b): b is import("@cw/shared").Paragraph => b.kind === "paragraph");
    const first = paras[0];
    const last = paras[paras.length - 1];
    if (!first || !last) return true; // image-only cell: consume Tab, nowhere to caret
    // Word selects the target cell's content.
    setSelection({
      anchor: { blockId: first.id, offset: 0 },
      focus: { blockId: last.id, offset: textOfRuns(last.runs).length },
    });
    return true;
  };

  const toggleStyle = (key: StyleKey): void => {
    if (selection && !isCollapsed(selection)) {
      dispatch(toggleCharStyle(key));
      return;
    }
    takeWord(); // what it has already stays as it is, and isn't underlined
    if (!selection) return;
    const block = blockById(doc, selection.focus.blockId);
    const inherited = block ? typingStyleAt(block.runs, selection.focus.offset) : undefined;
    const effective = { ...(inherited ?? {}), ...(pendingStyle ?? {}) } as Partial<CharStyle>;
    pendingStyle = { ...(pendingStyle ?? {}), [key]: !effective[key] };
    mirror.announce(say(`menus.${key}${pendingStyle[key] ? "On" : "Off"}`));
    notifyChange(); // pending toggle drives the ribbon's pressed state
  };

  // ---- transaction pipeline ------------------------------------------------

  /** Bookmark ranges are offset-precise, so they travel with edits — mapped
   *  through each applied op exactly like the selection and peer carets. */
  // Review anchors ride the SAME position-mapper as bookmarks (REVIEW.md §5.1):
  // suggestion + comment ranges travel through every applied core op, then GC
  // drops records whose text was removed.
  const rebaseReviewLayer = (mapPosition: (p: DocPosition) => DocPosition): void => {
    if (kept) kept = { ...kept, start: mapPosition(kept.start), end: mapPosition(kept.end) };
    review = rebaseReview(review, mapPosition);
    mapCommentDraft(mapPosition);
  };

  const notifyReviewChanged = (): void => {
    options.onReviewChanged?.(review);
  };

  const reviewAuthor = (): UserInfo => options.user ?? { id: "anon", firstName: "Anonymous", lastName: "" };

  /** Apply one locally-authored review op: mutate the layer and broadcast/persist
   *  it via the sink (with the core version it depends on). Returns its inverse
   *  for the undo coupling. */
  const applyLocalReviewOp = (op: ReviewOp): ReviewOp => {
    const res = applyReviewOp(review, op);
    review = res.layer;
    if (previewReview) previewReview = applyReviewOp(previewReview, op).layer;
    options.onReviewOpRecorded?.(op);
    return res.inverse;
  };

  let reviewDrawing: ((tree: LayoutTree) => ReviewDecorations) | null = null;

  /** Recompute + repaint review decorations from the current layer + layout
   *  tree. Without a new layout, unless other blocks are deleted now, or a reference to text that
   *  is suggested to go reads otherwise. */
  const refreshReviewDecorations = (): void => {
    if ((!reviewDrawing && deletedView.changed(doc, review)) || !sameShown(shown, displayDocument(doc, struckText(review)))) {
      relayout();
      refreshSelectionVisuals();
      refreshObjectFrame();
      paintRemoteCarets();
      refreshDecorations();
    }
    paint.setReviewDecorations(reviewDrawing ? reviewDrawing(tree) : decorate(review, tree, scope()));
  };

  /** Recompute + repaint embedder custom decorations against the current layout
   *  tree (paint-only, never relayout — mirrors refreshReviewDecorations). */
  const refreshDecorations = (): void => {
    // After those of the host, whose clicks go by their place in the list.
    const lost = mode === "view" ? [] : citationsWithoutSource(doc).map(({ blockId, start, end }): DecorationSpec =>
      ({ type: "underline", color: "#c50f1f", range: { anchor: { blockId, offset: start }, focus: { blockId, offset: end } } }));
    paint.setDecorations(resolveDecorations([...decorationSpecs, ...lost], tree, scope(), { selectionRects: rectsEverywhere(selectionRects), caretRect: caretAnywhere }));
  };

  /** Fire the `onClick` of the interactive decoration at a client point (if any);
   *  returns true when one handled the click so caret placement is skipped. */
  const dispatchDecorationClick = (clientX: number, clientY: number): boolean => {
    const idx = paint.decorationAt(clientX, clientY);
    if (idx === null) return false;
    const spec = decorationSpecs[idx];
    if (!spec?.onClick) return false;
    try {
      spec.onClick({ clientX, clientY });
    } catch (err) {
      console.error("[canvas-word] decoration onClick threw", err);
    }
    return true;
  };

  const movedBy = (ops: Op[], sel: DocSelection | null): DocSelection | null =>
    sel && { ...sel, anchor: mapPositionThrough(sel.anchor, ops), focus: mapPositionThrough(sel.focus, ops) };

  /** Whether this editor has put in or taken out a note. */
  let changedNotes = false;

  /** Apply local ops. Returns them as recorded (completed so they can be shared) and
   *  the ops that reverse them. `lenient` skips one whose target is gone, which can
   *  only happen when undoing around a collaborator's edit. `cut` gives the suggestions that
   *  they took text from, but for those that the action restores by itself. The last of `applied`,
   *  `numbered`, give the notes their numbers. */
  const runOps = (ops: Op[], lenient = false, preview = false): { applied: Op[]; inverses: Op[]; cut: (but: ReviewOp[]) => ReviewOp[]; numbered: Op[]; numbering: MapPosition[] } => {
    const [before, reviewBefore] = [doc, review];
    const applied: Op[] = [];
    const inverses: Op[] = [];
    const moves: MapPosition[] = [];
    const run = (raw: Op): void => {
      const op = unsuggested(completeOp(doc, raw), review, reviewAuthor().id);
      const res = lenient ? tryApplyEdit(doc, op) : applyEdit(doc, op);
      if (!res) return;
      inverses.unshift(res.inverse, ...restoreBookmarks(doc, res));
      doc = res.doc; // bookmarks included
      peersPast(remotePeers, res.mapPosition); // keep peer carets aligned with the edited text
      rebaseReviewLayer(res.mapPosition); // suggestion/comment anchors travel too
      applied.push(op);
      moves.push(res.mapPosition);
    };
    for (const op of ops) for (const own of lenient ? onlyOnce(doc, op) : [op]) shareStyles(doc, own, options.takesStyles?.() ?? true).forEach(run);
    const made = moves.length;
    let numbered: Op[] = [];
    if (!preview && (before.footnotes ?? before.endnotes ?? doc.footnotes ?? doc.endnotes) && withNotes([...applied, ...inverses])) {
      changedNotes = true;
      numbered = renumberedNotes(before, doc);
      numbered.forEach(run);
    }
    if (!preview) putBlank();
    const reviewAfter = review;
    const cut = (but: ReviewOp[]): ReviewOp[] => {
      const known = new Set(but.flatMap((op) => (op.type === "removeSuggestion" ? [op.id] : op.type === "addSuggestion" ? [op.s.id] : [])));
      const suggestions = reviewBefore.suggestions.filter((s) => !known.has(s.id));
      return cutBy({ ...reviewBefore, suggestions }, reviewAfter, applied, inverses).map((s) => ({ type: "addSuggestion", s }));
    };
    return { applied, inverses, cut, numbered, numbering: moves.slice(made) };
  };

  /** The document without the preview currently shown, or null when none is. */
  let previewBase: Document | null = null;
  /** The suggestions and comments that go with it: a preview takes text away and puts it back. */
  let previewReview: ReviewLayer | null = null;
  const setPreviewBase = (base: Document | null): void => {
    const was = previewBase !== null;
    previewBase = base;
    if (was !== (base !== null)) options.onPreview?.(base !== null);
  };

  /** A selection that exists in the current document. */
  const fitSelection = (sel: DocSelection | null): DocSelection | null => {
    if (!sel) return null;
    const fit = (p: DocPosition): DocPosition | null => {
      const block = blockById(doc, p.blockId);
      return block ? { blockId: p.blockId, offset: Math.min(p.offset, textOfRuns(block.runs).length) } : null;
    };
    const [anchor, focus] = [fit(sel.anchor), fit(sel.focus)];
    return anchor && focus ? { ...sel, anchor, focus } : null;
  };

  // `transient` marks a live drag/composition frame (column-grip drag, IME
  // preview): the drag always ends in a non-transient commit that runs the full
  // pass, so per-frame we relayout + repaint + reposition the caret/frame but
  // DEFER the heavy, drag-irrelevant work (search re-run, peer-caret and
  // review-overlay re-measurement) to that final commit.
  const afterMutation = (selectionAfter: DocSelection | null, transient = false, isRemote = false, cells: CellSelection | null = null): void => {
    const prevSelection = selection;
    relayout();
    selection = selectionAfter;
    if (selection && selectedObject && !transient) selectObject(null); // a caret replaces the object selection
    cellSelection = cells; // the ones from before are invalidated by any structural change
    refreshSelectionVisuals();
    refreshObjectFrame(); // images move/resize with reflow; frame follows
    refreshMultiSelectOverlay(); // co-selected outlines follow the reflow too
    if (searchQuery && !transient) {
      runSearch(); // live re-search while the find bar is open
      paintSearch();
    }
    // Only chase the caret into view when the user's own mutation actually MOVED it.
    // Edits that leave the caret where it is — e.g. dragging a table column
    // grip, which keeps the selection untouched — must not yank the viewport
    // back to a caret parked on another page (the resize "scroll jump" bug).
    const caretMoved =
      !prevSelection ||
      !selection ||
      prevSelection.focus.blockId !== selection.focus.blockId ||
      prevSelection.focus.offset !== selection.focus.offset;
    if (selection && isCollapsed(selection) && caretMoved && !isRemote) followCaret();
    if (!transient) {
      paintRemoteCarets(); // peers' carets re-measured against the new layout
      refreshReviewDecorations(); // suggestion/comment overlays re-measured too
      refreshDecorations(); // embedder custom decorations re-measured too
    }
    mirror.sync(state());
    notifyChange();
    options.onSelectionChange?.(selection);
  };

  /** Raw commit: applies core ops + already-decided review ops WITHOUT mode
   *  interception. Couples the review ops into the undo entry so Ctrl+Z reverses
   *  text + records as one action. Used by the mode-aware commit (after
   *  intercept) and by accept/reject. */
  const commitCore = (trn: Transaction, unnumbered: ReviewOp[]): void => {
    if (trn.origin !== "transient") takeBlank();
    const selectionBefore = selection;
    const before = doc;
    const { suggestions: suggestionsBefore, threads: threadsBefore } = review;
    if (trn.origin === "transient") previewReview ??= review;
    const { applied, inverses, cut, numbered, numbering } = runOps(trn.ops, false, trn.origin === "transient");
    // The numbers of notes can get longer.
    const reviewOps = numbering.length === 0 ? unnumbered : unnumbered.map((op): ReviewOp =>
      op.type === "addSuggestion" ? { ...op, s: numbering.reduce(mapSuggestion, op.s) } : op.type === "addThread" ? { ...op, t: numbering.reduce(mapThread, op.t) } : op);
    const selectionAfter = movedBy(numbered, trn.selectionAfter) ?? (bare && !selectedObject ? endOfStory() : null);
    if (keeping && trn.origin !== "transient") {
      // Before anybody hears of it, who may change more: then it moves along.
      const { text, end = selectionAfter?.focus } = keeping;
      keeping = null;
      kept = end && blockText(end.blockId)?.slice(Math.max(0, end.offset - text.length), end.offset) === text ? { start: { ...end, offset: end.offset - text.length }, end, text } : null;
    }
    // A preview always reverts itself with another transient edit before the real one
    // is committed; back at the start means it is over.
    let previewAfter: Document | null = null;
    if (trn.origin === "transient") {
      const base = previewBase ?? before;
      if (adoptDocument(base, doc) !== base) previewAfter = base;
      if (previewAfter) setPreviewBase(previewAfter);
      else review = previewReview!;
    } else {
      // Mirror the core edit into the document-history log (empty for a pure
      // deletion-suggestion; the recorder no-ops on empty ops). Before the review
      // ops, whose anchors already count on it.
      // A source whose citations were all deleted isn't with everybody.
      const sources = before.sources && applied.some(canCite) ? definitionOps(before, applied) : [];
      recorder.record([...sources, ...applied], trn.origin as ChangeOrigin, selectionAfter, Date.now());
    }
    // Review ops apply AFTER core ops, so their anchors are in post-core coords.
    const reviewInverses: ReviewOp[] = trn.origin === "transient" ? [] : cut(reviewOps);
    for (const rop of reviewOps) {
      const inverse = applyLocalReviewOp(rop);
      // The edit may have taken a suggestion's text, and the suggestion with it.
      const id = rop.type === "removeSuggestion" ? rop.id : rop.type === "addSuggestion" ? rop.s.id : undefined;
      const s = id === undefined ? undefined : suggestionsBefore.find((x) => x.id === id);
      const t = rop.type === "addThread" ? threadsBefore.find((x) => x.id === rop.t.id) : undefined; // it was cut, and is moved here
      reviewInverses.unshift(s ? { ...(rop.type === "addSuggestion" ? rop : { type: "addSuggestion" }), s } : t ? { type: "addThread", t } : inverse);
    }
    if (trn.origin !== "transient" && (trn.ops.length > 0 || reviewOps.length > 0)) {
      undoMgr.record({
        ops: applied,
        inverseOps: inverses,
        reviewOps,
        reviewInverses,
        selectionBefore,
        selectionAfter,
        origin: trn.origin,
        time: Date.now(),
      });
    }
    if (reviewOps.length > 0) notifyReviewChanged();
    afterMutation(selectionAfter, trn.origin === "transient");
    // Last, with the caret in place: collaborators' edits held back by the preview
    // arrive in this call, and move the caret along.
    if (!previewAfter) {
      previewReview = null;
      setPreviewBase(null);
    }
  };

  /** When the last suggestion was made; one of the next step is later. */
  let suggestedAt = 0;
  /** Said once each time suggesting is switched on. */
  let toldUntracked = false;
  const commit = (trn: Transaction): void => {
    // view-only: drop every local mutation, but a preview that is still shown has to go
    if (mode === "view" && !(previewBase && trn.origin === "transient")) return;
    if (bare && blank && trn.origin !== "transient") {
      const use = useOfBlank(trn.ops, blank);
      if (use === "look") {
        doc = applyOps(doc, trn.ops);
        blank = { ...blank, block: blockById(doc, blank.block.id)! };
        return afterMutation(trn.selectionAfter);
      }
      takeBlank();
      if (use === "content") trn = { ...trn, ops: withInsertion(doc, trn.ops, blank) };
    }
    if (mode === "suggest" && trn.origin !== "transient") {
      // Rewrite destructive edits into non-destructive review records.
      suggestedAt = Math.max(Date.now(), suggestedAt + 1);
      const r = intercept(trn, review, doc, reviewAuthor(), suggestedAt);
      commitCore(r.core, [...r.reviewOps, ...(trn.reviewOps ?? [])]);
      if (r.untracked && !toldUntracked) {
        toldUntracked = true;
        options.onNotice?.(say("menus.cantBeSuggested"));
      }
      return;
    }
    commitCore(trn, trn.reviewOps ?? []);
  };

  const bandLabel = (band: "header" | "footer", pageIndex: number): string => {
    const isThere = !!tree.pages[pageIndex]?.[band]?.length;
    return say(band === "header" ? (isThere ? "menus.editHeader" : "menus.addHeader") : isThere ? "menus.editFooter" : "menus.addFooter");
  };

  /** Tells somebody in a header or footer that this can't be there. */
  const onlyInText = (what: OnlyInText): boolean => {
    if (activeStory && mode !== "view") options.onNotice?.(say(`menus.${what}OnlyInText`), "info");
    return activeStory !== null;
  };

  const dispatch = (cmd: Command): void => {
    if (cmd.textOnly && onlyInText(cmd.textOnly)) return;
    const over = overPlaceholder(cmd);
    if (transient?.len) {
      const does = over(state());
      if (!does || (does.ops.length === 0 && !does.reviewOps?.length && isSelected(does.selectionAfter))) return; // the word goes on as if nothing was
      takeWord(); // it would count letters that nobody else has
    }
    const trn = over(state());
    if (trn) commit(trn);
  };

  // ---- citing ---------------------------------------------------------------
  const citationWatchers = new Set<() => void>();
  const citationEnv: CitationEnv = {
    surfaces,
    host: options.citations ?? {},
    state: () => {
      const s = state();
      const style = firstStyle(options.citations ?? {}, s.doc);
      return style ? { ...s, doc: { ...s.doc, citationSettings: { style } } } : s;
    },
    dispatch: (cmd) => dispatch(withStyle(cmd, firstStyle(options.citations ?? {}, doc))),
    insert: (cmd) => features.using("citations", () => doc, () => citationEnv.dispatch(cmd)),
    suggesting: () => mode === "suggest",
    focus: () => proxy.focus(),
    watch: (fn, signal) => {
      citationWatchers.add(fn);
      signal.addEventListener("abort", () => citationWatchers.delete(fn), { once: true });
    },
  };
  const takesCitations = (tell = false): boolean => {
    const takes = options.takesCitations?.() ?? true;
    if (!takes && tell) options.onNotice?.(say("menus.theServerHasToBeUpdated"), "info");
    return takes;
  };
  const withCitations: typeof withCitationDialogs = (use) => {
    if (mode !== "view" && takesCitations(true)) withCitationDialogs(use);
  };
  /** With the caret right beside a citation, another source goes into that one: "(A, 2020; B, 2021)". */
  const openCitation = (fieldId?: string): void => {
    const beside = !fieldId && selection && isCollapsed(selection) ? citedAtCaret() : null;
    if (beside?.kind === "citation") withCitations((ui) => ui.showCitationBox(citationEnv, beside.fieldId, true));
    else withCitations((ui) => ui.showCitationBox(citationEnv, fieldId));
  };
  const openSources = (tag?: string): void => withCitations((ui) => ui.showSources(citationEnv, tag));
  const insertBibliography = (): void => {
    if (!onlyInText("sources") && takesCitations(true)) citationEnv.insert(insertBibliographyCmd());
  };
  const citedAtCaret = (): CitedAtCaret | null => {
    const list = selectedObject ? doc.blocks.find((b) => b.id === selectedObject) : undefined;
    if (list && isBibliography(list)) {
      const { style, order } = deriveCitations(doc);
      return { kind: "bibliography", blockId: list.id, all: (list.data as BibliographyData).all === true, order: CITATION_STYLES.find((s) => s.id === style)!.numbered ? order : undefined };
    }
    const at = selection && !selectedObject ? citationAtPosition(doc, selection.focus) : null;
    const [one, more] = at?.items ?? [];
    return at ? { kind: "citation", fieldId: at.fieldId, tag: one && !more && sourcesOf(doc).has(one.tag) ? one.tag : undefined } : null;
  };

  /** undo/redo bypass commit(), so they need their own gate: in view mode only what a
   *  commenter may do, i.e. entries that leave the text alone. */
  const mayReplay = (entry: UndoEntry | undefined): boolean =>
    mode !== "view" || (options.commentOnly === true && entry !== undefined && entry.ops.length === 0);

  /** Suggestions that somebody else has accepted or rejected. */
  const decided = new Set<string>();
  /** Review ops of an undo or redo. One of the suggestions that the edit cut comes back only
   *  as long as nobody decided on it; what the action itself made or settled always does.
   *  Gives what undoes them. */
  const replayReview = (ops: ReviewOp[] = [], opposite: ReviewOp[] = []): ReviewOp[] => {
    const own = new Set(opposite.flatMap((op) => (op.type === "removeSuggestion" ? [op.id] : [])));
    const inverses: ReviewOp[] = [];
    for (const op of ops) {
      if (op.type === "addSuggestion" && !own.has(op.s.id) && decided.has(op.s.id)) continue;
      inverses.unshift(...undoingReview(review, op));
      applyLocalReviewOp(op);
    }
    if (ops.length > 0) notifyReviewChanged();
    return inverses;
  };

  const undo = (): void => {
    if (transient || kept) endWord();
    if (!mayReplay(undoMgr.nextUndo)) return;
    const { takeBack, foreign } = undoMgr.nextUndo ?? {};
    if (takeBack) {
      const changed = (foreign?.length ?? 0) > 0;
      if (!changed) undoMgr.clear();
      return takeBack(changed);
    }
    const entry = undoMgr.popUndo();
    if (!entry) return;
    takeBlank();
    const before = doc;
    entry.inverseOps = onlyOwnEdits(before, entry.inverseOps, entry.ops);
    const suggestions = new Map(review.suggestions.map((s) => [s.id, s]));
    const threads = new Map(review.threads.map((t) => [t.id, t]));
    const placed = (t: CommentThread): CommentThread => {
      const now = threads.get(t.id);
      return now ? { ...now, status: t.status, comments: t.comments } : t;
    };
    const { applied, inverses, cut } = runOps(keepingCited(before, entry.inverseOps), true);
    entry.ops = inverses;
    // Doing it again brings the suggestions back as they are now, with what was typed on, and
    // comments where they are now.
    const made = (entry.reviewOps ?? []).map((op) => (op.type === "addSuggestion" ? { ...op, s: suggestions.get(op.s.id) ?? op.s } : op.type === "addThread" ? { ...op, t: placed(op.t) } : op));
    entry.reviewOps = [...cut(made), ...made];
    if (inverses.some((op) => op.type === "setSource")) entry.citing = citingNow(doc.fields);
    // Undo is a real forward edit in history terms — record the inverse ops it
    // applied so the log faithfully replays the same end state. The notes and fields of
    // text that comes back were still here, but not with everybody.
    recorder.record([...definitionOps(before, [applied, entry.reviewInverses]), ...applied], "undo", entry.selectionBefore, Date.now());
    // Review inverses AFTER the text inverses, so anchors are valid when records
    // are restored (reverse application order — they were unshifted on record).
    // What somebody else deleted and brought back is theirs, and stays: still as a suggestion.
    const left = new Set(review.suggestions.flatMap((s) => (s.kind === "insert" && blockById(doc, s.anchor.start.blockId) ? [s.id] : [])));
    replayReview(fittingReview(review, entry.reviewInverses ?? []).filter((op) => op.type !== "removeSuggestion" || !left.has(op.id)), entry.reviewOps);
    putBlank(); // it can be where the caret goes
    afterMutation(fitSelection(entry.selectionBefore) ?? endOfStory());
    followCaret();
  };

  const redo = (): void => {
    if (transient || kept) endWord();
    if (!mayReplay(undoMgr.nextRedo)) return;
    const entry = undoMgr.popRedo();
    if (!entry) return;
    takeBlank();
    const before = doc;
    entry.ops = onlyOwnEdits(before, entry.ops, entry.inverseOps);
    const { applied, inverses } = runOps(keepingCited(before, entry.ops, entry.citing), true);
    entry.inverseOps = inverses;
    recorder.record([...definitionOps(before, [applied, entry.reviewOps]), ...applied], "redo", entry.selectionAfter, Date.now());
    const undoing = replayReview(entry.reviewOps, entry.reviewInverses);
    if (entry.ops.length === 0) entry.reviewInverses = undoing; // others can have answered or resolved it meanwhile
    putBlank(); // it can be where the caret goes
    afterMutation(fitSelection(entry.selectionAfter) ?? endOfStory());
    followCaret();
  };

  const applyRemote = (next: Document, via: Op[], ownEnd: DocPosition | null = null, by?: string, typedNow: DocPosition | null = null): void => {
    takeBlank();
    const before = doc;
    let sel = selection && allSoFar(doc, selection);
    const backwards = sel !== null && comparePositions(tree, sel.anchor, sel.focus, scope()) > 0;
    let placeGone = false;
    const typing = sel !== null && ownEnd !== null && isCollapsed(sel) && sel.focus.blockId === ownEnd.blockId && sel.focus.offset === ownEnd.offset;
    let inBody = activeStory && savedBodySelection; // where one goes back to from a header
    const bodyBackwards = inBody !== null && comparePositions(tree, inBody.anchor, inBody.focus) > 0;
    let at = doc;
    for (const op of via) {
      const res = tryApplyEdit(at, op);
      if (!res) continue;
      if (sel && takesPlace(at, op, res.doc, sel.focus)) placeGone = true;
      at = res.doc;
      peersPast(remotePeers, res.mapPosition, by); // peers' carets travel with the remote edit too
      rebaseReviewLayer(res.mapPosition); // remote insert shifts everyone's pins
      if (sel) sel = selectionPast(sel, op, res.mapPosition, ownEnd, backwards);
      if (inBody) inBody = selectionPast(inBody, op, res.mapPosition, null, bodyBackwards);
      if (ownEnd) ownEnd = endPast(ownEnd, op, res.mapPosition);
    }
    if (via.some((op) => op.type === "setDocument")) undoMgr.clear();
    else undoMgr.rebase(via);
    doc = adoptDocument(before, soundDocument(next));
    // Of two who changed notes at once, each has numbered them without the other's.
    if (changedNotes && mode !== "view" && via.some((op) => op.type !== "insertText" || withNotes([op]))) {
      const { applied } = runOps(renumberedNotes(undefined, doc));
      sel = movedBy(applied, sel);
      if (applied.length > 0) {
        undoMgr.rebase(applied);
        recorder.record(applied, "command", sel, Date.now());
      }
    }
    let restoredNow = false;
    // An earlier version is there now: nothing says where its text was, but the text itself.
    if (via.some((op) => op.type === "setDocument")) {
      sel = selection && (typing && typedNow && blockById(doc, typedNow.blockId) ? { anchor: typedNow, focus: typedNow } : (selectionIn(doc, before, selection) ?? selection));
      if (inBody) inBody = selectionIn(doc, before, savedBodySelection!);
      for (const peer of remotePeers.values()) if (peer.selection) peer.selection = selectionIn(doc, before, peer.selection);
      if (activeShapeText && sel && locateParagraph(doc, sel.focus.blockId)?.kind !== "shape") activeShapeText = null;
      restoredNow = true;
    }
    if (activeStory) savedBodySelection = inBody;
    const cells = restoredNow ? null : cellSelection && cellsIn(doc, before, cellSelection);
    if (cellSelection && !cells && sel) sel = { ...sel, anchor: sel.focus }; // only where the drag began
    const changed = doc !== before || via.length > 0;
    if (placeGone && mode !== "view" && !(typedNow && sel?.focus === typedNow)) heldTyping?.placeGone();
    putBlank();
    if (via.length > 0) notifyReviewChanged();
    if (changed) afterMutation(fitSelection(sel) ?? (sel && endOfStory()), false, true, cells);
    if (restoredNow && activeStory && sel && !selection) setStory(null); // the version has no such header
  };

  const restored = (takeBack: (changed: boolean) => void): void => {
    undoMgr.record({ ops: [], inverseOps: [], selectionBefore: null, selectionAfter: null, origin: "command", time: Date.now(), takeBack });
    notifyChange();
  };

  // ---- review actions (track changes + comments) --------------------------

  /** Pure review-layer action (comments, status) — no core ops. Undoable as a
   *  coupled review-only entry; repaints decorations (no relayout). */
  const recordReviewOnly = (ops: ReviewOp[]): void => {
    if ((mode === "view" && !options.commentOnly) || ops.length === 0) return;
    const reviewInverses: ReviewOp[] = [];
    for (const op of ops) {
      reviewInverses.unshift(...undoingReview(review, op));
      applyLocalReviewOp(op);
    }
    undoMgr.record({
      ops: [],
      inverseOps: [],
      reviewOps: ops,
      reviewInverses,
      selectionBefore: selection,
      selectionAfter: selection,
      origin: "command",
      time: Date.now(),
    });
    notifyReviewChanged();
    refreshReviewDecorations();
  };

  const caretIn = (a: { start: DocPosition; end: DocPosition }): boolean =>
    selection !== null && isWithin(tree, selection.focus, a, scope());
  const suggestionAtCaret = () => {
    const stop = currentStop();
    const gone = review.suggestions.filter((s) => s.id === stop);
    const here = new Set((gone.length > 0 ? gone : review.suggestions.filter((s) => rangesOf(s).some(caretIn))).flatMap((s) => settledWith(review, s)));
    return shownSuggestions(doc, review).find((s) => here.has(s));
  };

  const commitResolution = (resolve: () => Resolution | null): void => {
    if (mode === "view") return; // it changes the text
    takeWord();
    const r = resolve();
    if (!r) return;
    // The caret may be in a paragraph that goes.
    let at = doc;
    let selectionAfter = selection;
    for (const op of r.ops) {
      const res = tryApplyEdit(at, op);
      if (!res) continue;
      at = res.doc;
      if (selectionAfter) selectionAfter = { ...selectionAfter, anchor: res.mapPosition(selectionAfter.anchor), focus: res.mapPosition(selectionAfter.focus) };
    }
    commitCore({ ops: r.ops, selectionAfter, origin: "command" }, r.reviewOps);
  };

  /** Ordered [start,end] of the current selection (anchor/focus in doc order). */
  const orderedSelectionRange = (): { start: DocPosition; end: DocPosition } | null => {
    if (!selection) return null;
    const cmp = comparePositions(tree, selection.anchor, selection.focus, scope());
    return cmp <= 0
      ? { start: selection.anchor, end: selection.focus }
      : { start: selection.focus, end: selection.anchor };
  };

  // The @-mentionable roster = the embedder's configured base PLUS whoever is
  // live-editing the document right now (reusing presence: remotePeers already
  // carries each peer's UserInfo, maintained by setPeerPresence/removePeer).
  let knownUsers: UserInfo[] = options.knownUsers ?? [];
  const dedupeById = (users: UserInfo[]): UserInfo[] => {
    const seen = new Map<string, UserInfo>();
    for (const u of users) if (u.id && !seen.has(u.id)) seen.set(u.id, u);
    return [...seen.values()];
  };
  const mentionableUsers = (): UserInfo[] =>
    dedupeById([
      ...knownUsers,
      ...[...remotePeers.values()].map((p) => p.user).filter((u): u is UserInfo => !!u),
    ]);
  const mentionField = (mentions?: UserInfo[]) => (mentions && mentions.length > 0 ? { mentions } : {});

  const addComment = (body: Fragment, mentions?: UserInfo[], range = orderedSelectionRange()): string | null => {
    if (mode === "view" && !options.commentOnly) return null;
    if (!range || (bare && range.start.blockId === blank?.block.id)) return null;
    const author = reviewAuthor();
    const now = Date.now();
    const thread = {
      id: freshId(),
      anchor: { start: range.start, end: range.end },
      status: "open" as const,
      comments: [{ id: freshId(), author, body, createdAt: now, ...mentionField(mentions) }],
    };
    recordReviewOnly([{ type: "addThread", t: thread }]);
    return thread.id;
  };

  const replyToComment = (threadId: string, body: Fragment, mentions?: UserInfo[]): void => {
    recordReviewOnly([
      { type: "addComment", threadId, c: { id: freshId(), author: reviewAuthor(), body, createdAt: Date.now(), ...mentionField(mentions) } },
    ]);
  };

  const resolveThread = (threadId: string, resolved = true): void => {
    recordReviewOnly([{ type: "setThreadStatus", threadId, status: resolved ? "resolved" : "open" }]);
  };

  // Google-Docs-style comment affordance: in suggest mode, selecting text shows a
  // small floating "comment" chip next to the selection; clicking it expands into
  // the full composer. No ribbon icon needed.
  const comments = createCommentController({
    container,
    caretToContainer: (rect) => paint.caretToContainer(rect),
    getSelection: () => selection,
    selectedRange: orderedSelectionRange,
    getCellSelection: () => cellSelection,
    getTree: () => tree,
    getDoc: () => doc,
    getMode: () => mode,
    commentOnly: () => options.commentOnly ?? false,
    isOfferedElsewhere: () => hasTouchMenu() && (options.touch?.menu?.includes("comment") ?? true),
    scope,
    reviewAuthor,
    mentionableUsers,
    avatar: options.avatar,
    addComment,
    focusProxy: () => proxy.focus(),
    onShown: (el) => showBox(el),
  });
  const startComment = (): void => {
    if (mode === "view" && !options.commentOnly) return;
    if (selection && isCollapsed(selection) && !selectedObject) {
      const { blockId, offset } = selection.focus;
      const para = blockById(doc, blockId);
      const word = para && wordAt(textOfRuns(para.runs), offset);
      if (word) {
        setSelection({ anchor: { blockId, offset: word.start }, focus: { blockId, offset: word.end } });
        refreshSelectionVisuals();
      }
    }
    if (!selection || isCollapsed(selection) || cellSelection) return options.onNotice?.(say("menus.selectTextToComment"));
    comments.openComposer();
  };
  // The chip refresh is forward-declared (called from refreshSelectionVisuals + setMode).
  updateCommentAffordance = comments.updateAffordance;
  mapCommentDraft = comments.mapDraft;

  const remoteReview = together(() => {
    notifyReviewChanged();
    refreshReviewDecorations();
    if (!searchQuery) return;
    runSearch(); // what somebody has struck isn't found
    paintSearch();
  });

  const applyRemoteReviewOp = (op: ReviewOp): void => {
    review = applyReviewOp(review, op).layer;
    if (previewReview) previewReview = applyReviewOp(previewReview, op).layer;
    if (op.type === "removeSuggestion") decided.add(op.id);
    else if (op.type === "addSuggestion") decided.delete(op.s.id);
    remoteReview.run();
  };

  const dropReviewOp = (op: ReviewOp): void => {
    const back = undoMgr.forget(op);
    if (op.type === "addThread") applyRemoteReviewOp({ type: "removeThread", id: op.t.id });
    else if (op.type === "addComment") fittingReview(review, back ?? [{ type: "removeComment", threadId: op.threadId, commentId: op.c.id }]).forEach(applyRemoteReviewOp);
    else if (op.type === "addSuggestion") applyRemoteReviewOp({ type: "removeSuggestion", id: op.s.id });
    notifyChange();
  };

  const seedReview = (layer: ReviewLayer): void => {
    review = untangled(byParagraph(doc, soundReview(layer)));
    notifyReviewChanged();
    refreshReviewDecorations();
  };

  const setMode = (next: EditMode): boolean => {
    if (allowedModes && !allowedModes.includes(next)) return false;
    if (next === mode) return true;
    // End any crop session BEFORE the switch so it commits under the still-active
    // editable mode and never outlives it (crop is editing-only, session/UI state).
    if (objectFrame.isCropping()) exitCropMode(true);
    if (next === "view" && blank) setStory(null);
    mode = next;
    toldUntracked = false;
    pendingStyle = null; // clear pending preview on switch
    if (mode !== "suggest") {
      comments.hideChip();
      const draft = comments.takeDraft();
      if (draft && !comments.openDraft(draft)) options.onCommentLeft?.(draft);
    }
    updateCommentAffordance(); // reflect the new mode immediately
    paint.invalidatePages(tree.pages.map((p) => p.index)); // misspelled words aren't marked in view mode
    refreshDecorations(); // nor citations without a source
    options.onModeChanged?.(mode);
    notifyChange();
    return true;
  };

  // Paint any seeded review overlay once at startup (pages pick it up on mount).
  if (review.suggestions.length > 0 || review.threads.length > 0) refreshReviewDecorations();
  if (citationsWithoutSource(doc).length > 0) refreshDecorations();

  const setPeerPresence = (siteId: string, user: UserInfo | undefined, selection: PeerSelection | null): void => {
    remotePeers.set(siteId, { user, color: colorForId(user?.id ?? siteId), selection });
    paintRemoteCarets();
  };

  const removePeer = (siteId: string): void => {
    remotePeers.delete(siteId);
    paintRemoteCarets();
  };

  // ---- AutoCorrect (typographic) -------------------------------------------

  const isAutoformatOn = options.autoformat ?? isOnByDefault;
  // These change the paragraph, which a control in it can't.
  const STRUCTURAL: ReadonlySet<AutoformatRule> = new Set(["lists", "headings", "lines"]);

  // ---- Content controls (SDT): popups, typing rules ------------------------

  /** The control + props under the caret (focus side). */
  const sdtAtCaret = (): { id: string; props: NonNullable<Document["sdts"]>[string] } | null => {
    const focus = selection?.focus;
    const id = focus ? sdtAtPosition(doc, focus) : null;
    const props = id ? doc.sdts?.[id] : undefined;
    return id && props ? { id, props } : null;
  };

  /** Is what comes now to be in a control within a line? It can't have a second one, then. */
  const inInlineControl = (): boolean => !!selection && !!inlineSdtAtPosition(doc, selection.focus) && !selectedTemporary({ doc, selection });

  // Dropdown / combo / date chooser shown beside a content control (see ./sdtPopup).
  const sdtPopupCtl = createSdtPopup({
    container,
    caretToContainer: (rect) => paint.caretToContainer(rect),
    getDoc: () => doc,
    getTree: () => tree,
    scope,
    dispatch,
    focusProxy: () => proxy.focus(),
    onShown: (el) => showBox(el),
  });
  const closeSdtPopup = (): void => sdtPopupCtl.close();
  container.addEventListener("mousedown", closeSdtPopup);

  const insertWithAutoCorrect = (data: string): void => {
    const sdt = sdtAtCaret();
    if (sdt) {
      const { id, props } = sdt;
      // Not text-editable: locked content, pure dropdowns, checkboxes.
      const beside = selection && isCollapsed(selection) && besideFormChoice(doc, selection.focus);
      if (!beside && (props.lockContent || props.type === "dropDown" || props.type === "checkbox")) return;
      if (props.placeholder && !selectedTemporary({ doc, selection })) {
        // First keystroke replaces the gray prompt with real content.
        dispatch(setSdtContent(id, data));
        return;
      }
    }
    const field = selectedFormField({ doc, selection });
    if (field) return dispatch(setSdtContent(field, data));
    const typing = data.length === 1 && selection && isCollapsed(selection) && !cellSelection;
    dispatch(insertText(data));
    if (typing && selection) dispatch(autoformat(data, selection.focus, (rule) => isAutoformatOn(rule) && (!sdt || !STRUCTURAL.has(rule))));
  };

  // ---- Format painter --------------------------------------------------------

  let painter: { char: CharStyle; para: Partial<ParaStyle>; sticky: boolean } | null = null;
  let painterMouseUp: (() => void) | null = null;

  const cancelFormatPainter = (): void => {
    painter = null;
    delete container.dataset["painter"];
    container.style.cursor = "text";
    if (painterMouseUp) {
      window.removeEventListener("mouseup", painterMouseUp);
      painterMouseUp = null;
    }
  };

  const armFormatPainter = (sticky: boolean): void => {
    if (readonly) return; // view-only: the painter would only ever apply no-op edits
    if (painter) {
      cancelFormatPainter(); // pressing the button again disarms
      return;
    }
    if (!selection) return;
    const block = blockById(doc, selection.focus.blockId);
    const char = block ? typingStyleAt(block.runs, selection.focus.offset) : undefined;
    if (!block || !char) return;
    const { namedStyle: _ns, list: _list, ...para } = block.style;
    painter = { char: { ...char }, para, sticky };
    container.dataset["painter"] = "1";
    container.style.cursor = "copy";
    // Arming runs in the toolbar button's `click` (after its mouseup), so the
    // next mouseup IS the user's apply gesture — no skip needed.
    painterMouseUp = (): void => {
      setTimeout(() => {
        if (!painter || !selection) return;
        // range gesture → char + para; bare click → para only (Word)
        if (!isCollapsed(selection)) dispatch(setCharStyleCmd(painter.char));
        dispatch(setParaProps(painter.para));
        if (!painter.sticky) cancelFormatPainter();
      }, 0);
    };
    window.addEventListener("mouseup", painterMouseUp);
  };

  // ---- Find & replace ---------------------------------------------------------

  let searchQuery: FindQuery | null = null;
  let matches: Match[] = [];
  let matchIndex = -1;

  const runSearch = (): void => {
    matches = searchQuery ? findMatches(doc, searchQuery, (p) => isPlaced(p.id), struckText(review)) : [];
  };

  const paintSearch = (): void => {
    const rects = matches.flatMap((m) => {
      const range = { anchor: { blockId: m.blockId, offset: m.start }, focus: { blockId: m.blockId, offset: m.end } };
      const scopes = scopesOf(tree, m.blockId);
      return scopes.length > 0 ? scopes.flatMap((sc) => selectionRects(tree, range, sc)) : selectionRects(tree, range);
    });
    paint.setSearchRects(rects);
    matchIndex = Math.min(matchIndex, matches.length - 1);
    options.onSearchChange?.(searchState());
  };

  const searchState = (): SearchState => ({ index: matchIndex + 1, total: matches.length });

  const gotoMatch = (i: number): void => {
    if (matches.length === 0) {
      matchIndex = -1;
      return;
    }
    matchIndex = ((i % matches.length) + matches.length) % matches.length;
    const m = matches[matchIndex]!;
    goTo({ blockId: m.blockId, offset: m.start }, { blockId: m.blockId, offset: m.end });
  };

  const search: Editor["search"] = (query, opts = {}) => {
    searchQuery = { q: query, matchCase: opts.matchCase ?? false, wholeWord: opts.wholeWord ?? false };
    runSearch();
    matchIndex = matches.length > 0 ? -1 : -1;
    paintSearch();
    if (matches.length > 0) gotoMatch(0);
    return searchState();
  };

  const searchNav: Editor["searchNav"] = (dir) => {
    if (matches.length > 0) gotoMatch(matchIndex + dir);
    return searchState();
  };

  const replaceMatchTr = (m: Match, replacement: string): Command => () => ({
    ops: replaceOps(doc, m, replacement),
    selectionAfter: {
      anchor: { blockId: m.blockId, offset: m.start },
      focus: { blockId: m.blockId, offset: m.start + replacement.length },
    },
    origin: "command",
  });
  const searchReplaceCurrent: Editor["searchReplaceCurrent"] = (replacement) => {
    if (matchIndex < 0 || !matches[matchIndex]) return searchState();
    const from = matchIndex;
    const { blockId, start } = matches[from]!;
    if (hasWorkedOutText(doc, matches[from]!)) { gotoMatch(from + 1); return searchState(); }
    dispatch(replaceMatchTr(matches[from]!, replacement));
    // afterMutation re-ran the search; go on behind what was put in, which may hold the same word
    const next = matches.findIndex((m, i) => i >= from && (m.blockId !== blockId || m.start >= start + replacement.length));
    gotoMatch(Math.max(next, 0));
    return searchState();
  };

  const searchReplaceAll: Editor["searchReplaceAll"] = (replacement) => {
    // Back-to-front so earlier offsets stay valid — ONE transaction, one undo.
    const all = matches.filter((m) => !hasWorkedOutText(doc, m)).reverse();
    const count = all.length;
    if (count === 0) return 0;
    const cmd: Command = () => ({
      ops: all.flatMap((m) => replaceOps(doc, m, replacement)),
      selectionAfter: selection,
      origin: "command",
    });
    dispatch(cmd);
    return count;
  };

  const searchClear = (): void => {
    searchQuery = null;
    matches = [];
    matchIndex = -1;
    paint.setSearchRects([]);
  };

  // ---- IME composition: transient preview edits outside the undo stack -----

  const compositionStyle = (at: DocPosition): CharStyle | undefined => {
    const block = blockById(doc, at.blockId);
    const inherited = block ? typingStyleAt(block.runs, at.offset) : undefined;
    return inherited ? { ...inherited, underline: true } : undefined;
  };

  /** The word that is composed has lost its place, or began without one: it isn't shown in the text. */
  let homeless = false;
  /** What there is of it. */
  let composed = "";

  /** Also when a click has ended the hold meanwhile. */
  const keepUnplaced = (text: string): void => {
    if (!heldTyping?.takes(text) && text.trim() !== "") options.onUnplaced?.(text);
  };

  /** All that the keyboard had when a part of the word was left in the text for good, because it can't be found there any more. */
  let taken = "";
  /** All that the keyboard has of the word now. */
  let had = "";
  /** The word is put into the text, which nobody asked to see: the page stays where it is. */
  let isTaking = false;
  const inPlace = (take: () => void): void => {
    const was = isTaking;
    isTaking = true;
    try {
      take();
    } finally {
      isTaking = was;
    }
  };
  /** Somebody goes elsewhere, and the word is over. */
  const endWord = (): void => {
    inPlace(() => proxy.settle());
    kept = null;
    taken = "";
  };
  /** The word is recorded as it is now, and the keyboard goes on with it. */
  const takeWord = (): void => {
    if (!transient?.len || composed === "") return;
    const text = composed;
    inPlace(() => record(text, true));
    if (!kept) taken = had;
  };
  const blockText = (id: string): string | undefined => ((b) => b && textOfRuns(b.runs))(blockById(doc, id));
  /** What the keyboard has now takes the place of what was recorded of the word. False if that isn't there any more. */
  const goOn = (data: string, before: string): boolean => {
    const { start, end, text } = kept!;
    if (data === text) return true;
    const isGone = text !== "" && start.blockId === end.blockId && start.offset === end.offset; // what reads the same there is somebody else's
    const at = isGone ? undefined : [start, { ...end, offset: end.offset - text.length }].find((p) => p.offset >= 0 && blockText(p.blockId)?.slice(p.offset, p.offset + text.length) === text);
    if (!at) {
      [kept, taken] = [null, before];
      return false;
    }
    let same = 0;
    while (same < text.length && text[same] === data[same]) same++;
    if (/[\ud800-\udbff]/.test(text[same - 1] ?? "")) same--; // half a letter
    const { runs } = blockById(doc, at.blockId)!;
    const from = { ...at, offset: at.offset + same };
    const [was, now] = [at.offset + text.length, at.offset + data.length];
    const isNew = same === text.length;
    // What was chosen for the next letters is for those, not for what the word had already.
    const style = { ...typingStyleAt(runs, from.offset + (isNew ? 0 : 1)), ...(isNew ? pendingStyle : {}) } as CharStyle;
    const moved = (p: DocPosition): DocPosition => (p.blockId !== at.blockId || p.offset <= from.offset && p.offset !== was ? p : { ...p, offset: p.offset >= was ? p.offset + now - was : Math.min(p.offset, now) });
    heldTyping?.takes("");
    keeping = { text: data, end: { ...at, offset: now } };
    commit({
      ops: [
        ...(isNew ? [] : [{ type: "deleteRange", blockId: at.blockId, start: from.offset, end: was } as const]),
        ...(same < data.length ? [{ type: "insertText", at: from, text: data.slice(same), style } as const] : []),
      ],
      selectionAfter: selection && { ...selection, anchor: moved(selection.anchor), focus: moved(selection.focus) },
      origin: "typing",
    });
    keeping = null; // nobody may write here any more
    return true;
  };

  const onCompositionStart = (): void => {
    if (kept || transient?.len) return; // without an end before it, it is the same word
    taken = had = "";
    homeless = heldTyping?.takes("") ?? false;
    if (!homeless && mode === "view") return; // it isn't written here anyway, so nothing of it can be lost
    heldTyping?.composing(true);
    if (homeless) return;
    // A range selection is consumed by the composition (undoable, like typing over it).
    if (cellSelection || (selection && !isCollapsed(selection))) dispatch(deleteToType());
    transient = selection ? { at: selection.focus, len: 0 } : null;
  };

  const onCompositionUpdate = (all: string): void => {
    const before = had;
    had = all;
    if (kept && goOn(restOf(all, taken), before)) return;
    const data = restOf(all, taken);
    if (taken && !transient && !homeless) transient = selection ? { at: selection.focus, len: 0 } : null;
    if (transient || homeless) composed = data;
    if (!transient) return;
    if (transient.len === 0) {
      // Nothing was shown yet, so others' edits haven't waited.
      homeless = heldTyping?.takes("") ?? false;
      transient = homeless || !selection ? null : { at: selection.focus, len: 0 };
      if (!transient) return;
    }
    const ops: Op[] = [];
    if (transient.len > 0) {
      ops.push({
        type: "deleteRange",
        blockId: transient.at.blockId,
        start: transient.at.offset,
        end: transient.at.offset + transient.len,
      });
    }
    const style = compositionStyle(transient.at);
    if (data.length > 0) {
      const op: Op = { type: "insertText", at: transient.at, text: data };
      if (style) op.style = style;
      ops.push(op);
    }
    transient.len = data.length;
    const caretPos = {
      blockId: transient.at.blockId,
      offset: transient.at.offset + data.length,
    };
    commit({ ops, selectionAfter: { anchor: caretPos, focus: caretPos }, origin: "transient" });
  };

  const onCompositionEnd = (all: string): void => {
    if (destroyed) return;
    const part = restOf(all, taken);
    const isWritten = kept !== null && goOn(part, had);
    const data = restOf(all, taken);
    const unwritten = isWritten && kept && kept.text !== part ? restOf(part, kept.text) : ""; // nobody may write here any more
    kept = null;
    composed = taken = had = "";
    heldTyping?.composing(false);
    if (isWritten) return keepUnplaced(unwritten);
    record(data);
  };

  /** Puts the word into the text in place of its preview. `goesOn`: the keyboard isn't done with it. */
  const record = (data: string, goesOn = false): void => {
    if (!transient) {
      if (homeless) keepUnplaced(data);
      else if (data !== "" && !heldTyping?.takes(data)) insertWithAutoCorrect(data);
      return;
    }
    const { at, len } = transient;
    transient = null; // whoever hears of it and does something finds the text without it
    const shown = len > 0;
    composed = "";
    heldTyping?.takes(""); // others' edits have waited for this, and can take the place now
    // Remove the transient preview, then commit the final text as ONE undoable insert.
    if (len > 0) {
      commit({
        ops: [{ type: "deleteRange", blockId: at.blockId, start: at.offset, end: at.offset + len }],
        selectionAfter: { anchor: at, focus: at },
        origin: "transient",
      });
    }
    if (data === "" || heldTyping?.takes(data)) return;
    const before = doc;
    if (goesOn) keeping = { text: data };
    dispatch(insertText(data));
    keeping = null;
    if (shown && doc === before) keepUnplaced(data); // nobody may write here any more
  };

  // ---- input layer wiring ---------------------------------------------------

  /** True when the caret sits in a control whose content must not be edited. */
  const sdtBlocksEdit = (): boolean => {
    const sdt = sdtAtCaret();
    return !!sdt && (sdt.props.lockContent === true || sdt.props.type === "dropDown");
  };

  /** At the start of the document, if there is none and nothing else is selected. */
  const placeFirstCaret = (): void => {
    if (selection || selectedObject || cellSelection || activeStory || clickedObject) return;
    const edges = documentEdges(tree);
    if (edges) setSelection({ anchor: edges.start, focus: edges.start });
  };

  const proxy = createImeProxy(container, {
    onInput: placeFirstCaret,
    readonly,
    hasKeyboard: options.hasKeyboard,
    hasToolbar: !!options.onFocusToolbar,
    onInsertText: (text) => {
      if (!heldTyping?.takes(text)) insertWithAutoCorrect(text);
    },
    onDeleteBackward: (by) => {
      if (heldTyping?.takesBack()) return;
      if (sdtBlocksEdit()) return;
      dispatch(keepingFormField(deleteBackward(by), mode === "suggest"));
      followCaret(); // it may stay where it is, as after Delete
    },
    onDeleteForward: (by) => {
      if (heldTyping?.takes("")) return;
      if (sdtBlocksEdit()) return;
      dispatch(keepingFormField(deleteForward(by), mode === "suggest"));
      followCaret();
    },
    onSplitParagraph: () => {
      if (heldTyping?.takes("\n")) return;
      // Only INLINE controls block Enter (they can't span a paragraph break).
      // Block-level controls wrap whole paragraphs/tables and may hold several
      // paragraphs (Word's behaviour), so Enter splits and the new paragraph
      // stays inside the control — see splitParagraph / the splitParagraph op.
      const focus = selection?.focus;
      if (focus && inInlineControl()) {
        const split = splitAtFormField(doc, focus);
        if (split) dispatch(split);
        return;
      }
      const at = selection && isCollapsed(selection) ? selection.focus : null;
      dispatch(splitParagraph());
      if (at) dispatch(autoformat("\n", at, isAutoformatOn));
    },
    onPaste: (clip) => (clip.text && heldTyping?.takes(clip.text)) || (lateCopy && !clip.own ? void lateCopy.then(() => pasteClip({ ...clip, own: recall(clip.text) })) : pasteClip(clip)),
    onCompositionStart,
    onCompositionUpdate,
    onCompositionEnd,
  });

  // What is pressed is meant for the text with the word in it, and others' edits, which waited for
  // it, come in before the place is looked for. A tap comes as a mouse as well.
  const onPressed = (ev: Event): void => {
    if (!ev.composedPath().includes(proxy.el)) endWord();
  };
  window.addEventListener("mousedown", onPressed, true);

  const mirror = createA11yMirror(proxy.el);
  proxy.el.addEventListener("focus", () => void loadOwnClip(), { once: true });
  // Somebody who comes here by keyboard needs a caret to move. After a moment, because a
  // click places its own.
  proxy.el.addEventListener("focus", () => setTimeout(() => proxy.hasFocus() && placeFirstCaret()));

  let taps = 0;
  const controller = createSelectionController({
    container,
    getTree: () => tree,
    getDoc: () => doc,
    getSelection: () => selection,
    setSelection: (sel) => {
      taps++;
      setSelection(sel);
    },
    getClipboard: (cut) => clipboardPayload(cut),
    onCopied: (copied) => void addPicture(copied),
    setCellSelection,
    clientToPage: (x, y) => paint.clientToPage(x, y),
    getGridSpacing: () => paint.getGridSpacing(),
    isSnapToGrid: () => paint.getSnapToGrid(),
    focusProxy: () => void (touch?.isBusy() || proxy.focus()), // holding a word doesn't call up the keys
    onDeleteSelection: () => {
      if (selectedObject) return deleteSelectedObjectInternal();
      dispatch(keepingFormField(deleteBackward(), mode === "suggest"));
      followCaret();
    },
    getStory: () => activeStory,
    setStory,
    canAddBand: () => mode !== "view",
    decorationAt: (x, y) => paint.decorationAt(x, y),
    onDecorationClick: (x, y) => dispatchDecorationClick(x, y),
    onStruckClick: ({ pageIndex, x, y }) => {
      const id = struckAt(tree, pageIndex, x, y);
      const s = review.suggestions.find((x) => x.id === id);
      if (!s) return false;
      // What happened to a table is noted at the table, where the caret can't be.
      const at = blockById(doc, s.anchor.start.blockId) ? s.anchor.start : hitTest(tree, pageIndex, x, y);
      if (!at) return false;
      struckStop = { id: s.id, at: { anchor: at, focus: at } };
      setSelection(struckStop.at);
      return true;
    },
    selectObject,
    toggleObjectSelection,
    hasSelectedObject: () => selectedObject !== null,
    cycleObjectFocus,
    nudgeSelectedObject,
    deleteSelectedObject: deleteSelectedObjectInternal,
    startColumnDrag,
    setColumnGuide: (guide) => paint.setColumnGuide(guide),
    startRowDrag,
    setRowGuide: (guide) => paint.setRowGuide(guide),
    applyObjectMove: (blockId, x, y, transient) => {
      let ox = x;
      let oy = y;
      const shp = locateShape(doc, blockId)?.block;
      // F2: clamp the committed drop to the page so a shape can never be dragged
      // fully off-page and lost. The live preview (transient) drags freely; only the
      // final "command" is clamped. Derive the anchor origin from the CURRENT laid-out
      // rect minus its current offset (a consistent pair) so any relativeFrom frame works.
      if (!transient) {
        const anchor = shp?.anchor ?? locateImage(doc, blockId)?.image.anchor;
        const rect = objectRect(objects(), blockId);
        const pg = rect ? tree.pages[rect.pageIndex] : undefined;
        if (anchor && rect && pg) {
          const c = clampAnchorOffsetToPage(
            { x: rect.x - anchor.offsetXPx, y: rect.y - anchor.offsetYPx },
            { x, y },
            { width: rect.width, height: rect.height },
            { width: pg.widthPx, height: pg.heightPx },
          );
          ox = c.x;
          oy = c.y;
        }
      }
      dispatch(
        (shp ? moveAnchoredShape : moveAnchoredImage)(blockId, ox, oy, transient ? "transient" : "command"),
      );
      // E4: announce once on the move COMMIT (not the per-frame transient previews),
      // and only for an anchored shape — moveAnchoredShape no-ops otherwise. Announce
      // the CLAMPED final position (ox/oy), matching what F2 actually committed.
      if (!transient && shp?.anchor) mirror.announce(describeShapeMoved(shp, ox, oy));
    },
    onTab,
    followCaret,
    movePage,
    say: (message) => mirror.announce(message),
    ...(options.onFocusToolbar ? { focusToolbar: options.onFocusToolbar } : {}),
    onSdtPress: sdtPopupCtl.handlePress,
    // ---- shape text box editing (issue #219) ----
    getActiveShapeText: () => activeShapeText,
    getShapeScope: () => shapeScope(),
    getShapeTextParagraphs: (shapeId) => locateShape(doc, shapeId)?.block.text?.blocks ?? [],
    shapeTextRect: (shapeId) => objectRect(objects(), shapeId),
    shapeHasText: shapeHasEditableText,
    enterShapeText,
    exitShapeText,
    enterSelectedShapeText,
    startShapeText,
    jumpToBlock: (blockId: string): void => {
      // Word: Ctrl+click on a TOC entry moves the caret to the heading.
      if (!blockById(doc, blockId)) return;
      setSelection({ anchor: { blockId, offset: 0 }, focus: { blockId, offset: 0 } });
      const rect = caretRect(tree, { blockId, offset: 0 });
      if (rect) paint.ensureVisible(rect);
    },
    onAnchorJump: (anchorName, fromBlockId) => goToAnchor(anchorName, fromBlockId),
  });

  /** Over a selection now, or at a caret for what is typed next. */
  const setCharStyle = (chosen: Partial<CharStyle>): void => {
    // A Japanese or Chinese font is chosen for that text too, which may have had its own.
    const family = chosen.fontFamily;
    const patch = family && chosen.fontFamilyEastAsia === undefined && namesEastAsianFont(family) ? { ...chosen, fontFamilyEastAsia: family } : chosen;
    if (selection && !isCollapsed(selection)) {
      dispatch(setCharStyleCmd(patch));
      return;
    }
    takeWord();
    if (!selection) return;
    pendingStyle = { ...(pendingStyle ?? {}), ...patch }; // applies to next typed text
    mirror.announce(say("menus.formattingSetForNextText"));
    notifyChange(); // keep the ribbon's font/size controls in sync
  };
  const align = (align: ParaStyle["align"]): void => {
    if (selectedObject) {
      if (align === "justify") return; // objects don't justify
      if (selectedIsImage()) dispatch(setImageProps(selectedObject, { align }));
      else if (selectedIsShape()) dispatch(setShapeProps(selectedObject, { align }));
      else dispatch(setEquationAlignCmd(selectedObject, align)); // display equation
      return;
    }
    dispatch(setAlignment(align));
  };
  const caretStyle = (): Partial<CharStyle> => {
    const block = selection && blockById(doc, selection.focus.blockId);
    return { ...(block ? typingStyleAt(block.runs, selection!.focus.offset) : {}), ...(pendingStyle ?? {}) };
  };
  const stepFontSize = (direction: 1 | -1, by: "point" | "preset"): void => {
    if (selection && !isCollapsed(selection)) dispatch(stepFontSizeCmd(direction, by));
    else setCharStyle({ fontSizePx: steppedFontSize(caretStyle().fontSizePx ?? DEFAULT_CHAR_STYLE.fontSizePx, direction, by) });
  };

  const keymapHandler = createKeymapHandler({
    dispatch,
    insert: (cmd) => {
      leaveObject();
      dispatch(cmd);
    },
    undo,
    redo,
    toggleStyle,
    setCharStyle,
    toggleBaseline: (which) => {
      if (selection && !isCollapsed(selection)) dispatch(toggleVerticalAlign(which));
      else setCharStyle({ verticalAlign: caretStyle().verticalAlign === which ? undefined : which });
    },
    stepFontSize,
    align,
    indent: (direction) => {
      const inList = selection && blockById(doc, selection.focus.blockId)?.style.list;
      dispatch(inList ? changeListLevel(direction) : adjustIndentCmd(direction * (options.behavior?.indentStepPx ?? INDENT_STEP_PX)));
    },
    editLink: () => editLink(selection && linkAtPosition(doc, selection.focus)),
    comment: () => startComment(),
    cite: () => openCitation(),
    canCite: () => mode !== "view" && features.on("citations") && takesCitations(),
    spelling: () => void nextMistake(),
    canCheckSpelling: () => mode !== "view" && spelling.options !== null,
    canEdit: () => mode !== "view",
    canComment: () => mode !== "view" || options.commentOnly === true,
    ...(options.isHostShortcut ? { isHostShortcut: options.isHostShortcut } : {}),
  });
  container.addEventListener("keydown", keymapHandler);

  // ---- clipboard (context-menu Cut/Copy/Paste) -----------------------------
  // Copy/cut serialize the model fragment to the async Clipboard API; paste
  // reads it back. The keyboard path still flows through the native copy/cut
  // events on the controller — these are the menu's gesture-driven equivalents.

  const orderedSelection = (): [DocPosition, DocPosition] | null => {
    if (!selection || isCollapsed(selection)) return null;
    const cmp = comparePositions(tree, selection.anchor, selection.focus, scope());
    return cmp <= 0 ? [selection.anchor, selection.focus] : [selection.focus, selection.anchor];
  };

  const selectedRanges = (): { para: Paragraph; start: number; end: number }[] => {
    const whole = (para: Paragraph) => ({ para, start: 0, end: textOfRuns(para.runs).length });
    if (cellSelection) {
      const found = findTableById(doc, cellSelection.tableId);
      if (!found) return [];
      const grid = buildTableGrid(found.table);
      const { anchor: a, focus: f } = cellSelection;
      const r = normalizeRect(grid, { r0: a.row, c0: a.col, r1: f.row, c1: f.col });
      const cells = new Set(grid.slots.slice(r.r0, r.r1 + 1).flatMap((row) => row.slice(r.c0, r.c1 + 1).map((s) => s?.cell)));
      return [...cells].flatMap((c) => c?.blocks ?? []).flatMap((b) => (b.kind === "paragraph" ? [whole(b)] : []));
    }
    const o = orderedSelection();
    if (!o) return [];
    const [from, to] = [blockIndexOf(doc, o[0].blockId), blockIndexOf(doc, o[1].blockId)];
    if (from < 0 || to < from) return [];
    // A selection in the body passes over text boxes, headers and footers.
    const [boxes, bands] = [shapeTextParagraphIds(doc), bandParagraphIds(doc)];
    const [inBox, inBand] = [boxes.has(o[0].blockId), bands.has(o[0].blockId)];
    return paragraphsOf(doc)
      .slice(from, to + 1)
      .filter((p) => boxes.has(p.id) === inBox && bands.has(p.id) === inBand)
      .map((p) => {
        const { para, start, end } = whole(p);
        return { para, start: p.id === o[0].blockId ? o[0].offset : start, end: p.id === o[1].blockId ? o[1].offset : end };
      });
  };

  // The clipboard flavors for the active selection: a rectangular cell selection
  // serializes as an HTML table + tab-separated text; otherwise the text range.
  const clipboardPayload = (cut = false): Copied | null => {
    let copied: (Flavors & { id?: string }) | null;
    const show = tokensOn(tree, scope());
    if (selectedObject) {
      const { html, text } = copyObjects(doc, review, new Set(allSelectedObjectIds()), tokensInBoxes(objects(), doc, allSelectedObjectIds()));
      const id = uuid();
      copied = { html: `<div data-cw-copy="${id}">${html}</div>`, text, id };
    } else if (cellSelection) {
      const { tableId, anchor: a, focus: f } = cellSelection;
      copied = copyCells(doc, review, tableId, { r0: a.row, c0: a.col, r1: f.row, c1: f.col }, show);
    } else {
      const o = orderedSelection();
      const pages = new Map(tree.pages.flatMap((p) => p.blocks.flatMap((b) => (b.toc ? [[b.blockId, b.toc.numText] as const] : []))));
      copied = o && copyRange(doc, review, o[0], o[1], pages, show, selection?.all);
    }
    if (!copied) return null;
    const own = ownPayload(cut);
    const all = { ...copied, own: own() };
    const image = selectedObject && coSelected.length === 0 ? locateImage(doc, selectedObject)?.image : null;
    pictureCopied = image?.mediaId && mediaStore().has(image.mediaId) ? image : null;
    lateCopy = ownClip ? null : loadOwnClip().then(() => void (all.own = own()));
    remember(all);
    if (cut && copied.hidden && mode === "edit" && !sdtBlocksEdit()) {
      const tell = (): void => void (all.own || options.onNotice?.(say("menus.hiddenTextWasCutAsWell")));
      if (lateCopy) void lateCopy.then(tell);
      else tell();
    }
    return all;
  };
  /** The last copy was made before our own type could be loaded, and is on the clipboard without it. */
  let lateCopy: Promise<void> | null = null;
  /** What is selected now, for our own type. */
  const ownPayload = (cut: boolean): (() => string | null) => {
    const [of, layer, cells, o, all, objects] = [doc, review, cellSelection, orderedSelection(), selection?.all, selectedObject && new Set(allSelectedObjectIds())];
    return () => {
      const table = cells && findTableById(of, cells.tableId)?.table;
      const excerpt = objects ? ownClip?.excerptOfObjects(of, layer, objects) : cells
        ? table && ownClip?.excerptOfCells(of, layer, table, { r0: cells.anchor.row, c0: cells.anchor.col, r1: cells.focus.row, c1: cells.focus.col })
        : o && ownClip?.excerptOf(of, layer, o[0], o[1], all);
      return (excerpt && ownClip?.writeOwn({ ...excerpt, ...(cut ? { cut } : {}) }, clipSource)) || null;
    };
  };
  /** What says that something copied is from this document, also in another tab. */
  const clipSource = options.docId ?? uuid();

  /** Put a copied picture beside the HTML, for programs that don't read that. It takes longer than a copy event waits. */
  const addPicture = async ({ html, id }: Copied, image = pictureCopied): Promise<void> => {
    if (!image || !id || typeof ClipboardItem === "undefined" || !navigator.clipboard?.write) return;
    const made = (async () => {
      const picture = await (ownClip ?? (await import("./input/ownClip"))).pictureOf(image);
      if (!isLast(id)) throw new Error("something else was copied");
      return picture;
    })();
    // Other programs know nothing of how it is cropped and turned.
    const seen = async (): Promise<string> => {
      const { png, widthPx, heightPx } = await made;
      if (!image.crop && !image.rotation) return html;
      const src = `data:image/png;base64,${bytesToBase64(new Uint8Array(await png.arrayBuffer()))}`;
      return html.replace(/ src="[^"]*" width="[^"]*" height="[^"]*"/, () => ` src="${src}" width="${widthPx}" height="${heightPx}"`);
    };
    try {
      await navigator.clipboard.write([new ClipboardItem({ "text/html": seen().then((h) => new Blob([h], { type: "text/html" })), "image/png": made.then((m) => m.png) })]);
    } catch {
      /* the HTML is there already */
    }
  };
  /** The picture, if that is all that was copied last. */
  let pictureCopied: ImageBlock | null = null;

  /** False if it isn't on the clipboard. `atOnce`: a phone only allows it within the tap. */
  const copySelection = async (cut = false, atOnce = false): Promise<boolean> => {
    const payload = clipboardPayload(cut);
    if (!payload) return false;
    const picture = pictureCopied;
    if (lateCopy && !atOnce) await lateCopy;
    const { html, text } = payload;
    // Only a copy event takes our own type.
    let done = false;
    const onCopyEvent = (ev: ClipboardEvent): void => {
      putOn(ev.clipboardData, payload);
      ev.preventDefault();
      ev.stopImmediatePropagation();
      done = true;
    };
    document.addEventListener("copy", onCopyEvent, true);
    try {
      done = document.execCommand?.("copy") === true && done;
    } finally {
      document.removeEventListener("copy", onCopyEvent, true);
    }
    if (done) return (void addPicture(payload, picture), true);
    try {
      await navigator.clipboard.write([
        new ClipboardItem({
          "text/html": new Blob([html], { type: "text/html" }),
          "text/plain": new Blob([text], { type: "text/plain" }),
        }),
      ]);
      return true;
    } catch {
      try {
        await navigator.clipboard.writeText(text);
        return true;
      } catch {
        return false; // clipboard unavailable (no permission / insecure context)
      }
    }
  };

  /** Copy or cut from a menu for fingers. What couldn't be copied stays, and that is said. */
  const copyByFinger = async (cut = false): Promise<void> => {
    // Somebody else's edit elsewhere gives us a new selection that says the same.
    const says = (): string | null => {
      const ids = selectedObject ? allSelectedObjectIds() : [];
      const ends = selectedObject ? ids : cellSelection ? [cellSelection.tableId] : orderedSelection()?.map((p) => p.blockId) ?? [];
      const contents = selectedObject ? ids.map((id) => contentBetween(doc, id, id)) : ends.length > 0 ? [contentBetween(doc, ends[0]!, ends.at(-1)!)] : [null];
      return contents.includes(null) ? null : JSON.stringify([ids, selectedObject ? null : cellSelection ?? orderedSelection(), contents]);
    };
    const said = cut ? says() : null;
    const before = doc;
    const isCopied = await copySelection(cut, true);
    if (!isCopied) return options.onNotice?.(say(cut ? "menus.browserDidntCut" : "menus.browserDidntCopy"));
    if (!cut) return;
    if (says() === said && (said !== null || doc === before)) deleteSelected();
    else options.onNotice?.(say("menus.copiedButNotCut"));
  };

  const deleteSelected = (): void => (selectedObject ? deleteSelectedObjectInternal() : dispatch(keepingFormField(deleteBackward(), mode === "suggest")));

  const paste = (pasted: Pasted, plain = false): void => {
    dispatch(insertPasted(pasted, { citations: takesCitations(), plain, author: options.shared?.() ? reviewAuthor() : undefined, maxImageWidthPx: (selection && cellRoomPx(doc, selection.focus.blockId)) ?? contentWidth() }));
  };

  const pastePlain = (text: string): void => {
    const focus = selection?.focus;
    const table = focus && isInCell(doc, focus.blockId) ? plainTable(text) : null;
    if (table) return paste({ blocks: [table], lists: [], inline: false, missingImages: 0 });
    // A control within a line can't hold a second one.
    const oneLine = inInlineControl();
    const blocks = plainLines(oneLine ? joinLines(text, " ", /[\r\n]/) : text);
    paste({ blocks, lists: [], inline: blocks.length === 1, missingImages: 0 }, true);
  };

  /** Insert picture files at the caret. */
  const insertImageFiles = async (files: Blob[]): Promise<void> => {
    if (mode === "view" || sdtBlocksEdit()) return;
    const read = await Promise.allSettled(files.map(storeImage));
    const blocks = read.flatMap((r) => (r.status === "fulfilled" ? [r.value] : []));
    if (blocks.length < files.length) options.onNotice?.(say("menus.pictureNotOpened"));
    if (blocks.length > 0) paste({ blocks, lists: [], inline: false, missingImages: 0 });
  };

  const tellMissing = (missing: number): void => {
    if (missing > 0) options.onNotice?.(missing === 1 ? say("menus.pictureLeftOut") : say("menus.picturesLeftOut", { n: missing }));
  };

  /** What an editor copied, with all that belongs to it. False if that can't stand at the caret. */
  const pasteOwn = (data: string): Promise<boolean> | boolean => {
    if (!ownClip) return loadOwnClip().then(() => !!ownClip && pasteOwn(data));
    const { imagesOf, insertExcerpt, isObject, readOwn, storeOwn } = ownClip;
    const clip = readOwn(data);
    if (!clip || inInlineControl()) return false;
    const put = (missing: number): boolean => {
      if (transient || kept) endWord();
      const trn = overPlaceholder(insertExcerpt(clip.excerpt, { review, same: clip.from === clipSource, author: options.shared?.() ? reviewAuthor() : undefined, citations: takesCitations(), captionLists: options.takesCaptionLists?.() !== false }))(state());
      if (!trn) {
        const at = selection && locateParagraph(doc, selection.focus.blockId)?.kind;
        if ((at !== "shape" && at !== "footnote" && at !== "endnote") || !clip.excerpt.doc.blocks.every(isObject)) return false;
        options.onNotice?.(say(at === "shape" ? "menus.cantStandInTextBox" : "menus.cantStandInNote"));
        return true;
      }
      commit(trn);
      tellMissing(missing);
      return true;
    };
    return imagesOf(clip.excerpt).length === 0 ? put(0) : storeOwn(clip, doc).then(put);
  };

  /** `looked`: for what a selected object was, by its id. */
  const pasteClip = (clip: Clip, plain = false, looked = false): void => {
    if (mode === "view" || sdtBlocksEdit()) return;
    const copy = plain || clip.own ? undefined : copyIn(clip.html);
    if (copy && !looked) return void recallCopy(copy).then((own) => pasteClip({ ...clip, own }, false, true));
    const { text } = clip;
    const beside = selectedObject && besideObject(selectedObject);
    if (beside) setSelection({ anchor: beside, focus: beside });
    if (cellSelection) {
      const table = findTableById(doc, cellSelection.tableId)?.table;
      const { anchor: a, focus: f } = cellSelection;
      const cell = table && buildTableGrid(table).slots[Math.min(a.row, f.row)]?.[Math.min(a.col, f.col)]?.cell;
      const first = cell?.blocks.find((b) => b.kind === "paragraph");
      if (!first) return;
      setCellSelection(null);
      const at = { blockId: first.id, offset: 0 };
      setSelection({ anchor: at, focus: at });
    }
    const url = text ? linkOf(text.trim()) : null;
    if (url && !plain && selection && !isCollapsed(selection) && selection.anchor.blockId === selection.focus.blockId) return dispatch(setLinkCmd(url));

    const own = !plain && clip.own ? pasteOwn(clip.own) : false;
    if (own === true) return;
    if (own) return void own.then((done) => done || pasteClip({ ...clip, own: null }, false, true));

    if (!plain && clip.html && !pasteMath && hasMath(clip.html)) {
      if (pasteMath === undefined) return void import("./input/pasteMath").catch(() => null).then((m) => ((pasteMath = m), pasteClip({ ...clip, own: null }, false, true)));
      pasteMath = undefined; // the next time it may be there
    }
    const pasted = !plain && clip.html ? parsePasted(clip.html, pasteMath ?? null) : null;
    const pictures = plain ? [] : clip.files.filter((f) => f.type.startsWith("image/"));
    // A picture copied in a browser comes both as itself and as HTML with its address;
    // cells copied in Excel come both as a table and as a picture of it.
    if (pictures.length > 0 && !copy && !text?.trim() && !pasted?.blocks.some((b) => b.kind !== "image")) return void insertImageFiles(pictures);
    if (!pasted || inInlineControl()) {
      if (text) pastePlain(text);
      return;
    }
    const images = pastedImages(pasted);
    if (images.length === 0) {
      paste(pasted);
      tellMissing(pasted.missingImages);
      return;
    }
    void storePasted(images).then((unreadable) => {
      paste(pasted);
      tellMissing(pasted.missingImages + unreadable);
    });
  };

  /** `tell`: say why nothing came of it. */
  const pasteFromClipboard = async (plain = false, tell = false): Promise<void> => {
    if (sdtBlocksEdit()) return;
    const clip: Clip = { html: null, text: null, files: [] };
    try {
      // Without this a browser takes Word's lists and styles out of the HTML.
      const items = await (navigator.clipboard.read as (o?: { unsanitized: string[] }) => Promise<ClipboardItems>)({ unsanitized: ["text/html"] }).catch((err: unknown) => {
        // Asked a second time, an iPhone would show its own button again.
        if (tell && (err as Partial<DOMException>)?.name === "NotAllowedError") throw err;
        return navigator.clipboard.read();
      });
      for (const it of items) {
        for (const type of it.types) {
          const blob = await it.getType(type);
          if (type === "text/html") clip.html = await blob.text();
          else if (type === "text/plain") clip.text = await blob.text();
          else if (type.startsWith("image/")) clip.files.push(new File([blob], "picture", { type }));
        }
      }
    } catch (err) {
      try {
        if (tell && (err as Partial<DOMException>)?.name === "NotAllowedError") throw err;
        clip.text = await navigator.clipboard.readText();
      } catch {
        // clipboard read blocked
        if (tell) options.onNotice?.(say("menus.browserDidntPaste"));
        return;
      }
    }
    if (tell && !clip.html && !clip.text && clip.files.length === 0) return options.onNotice?.(say("menus.thereIsNothingToPaste"), "info");
    pasteClip({ ...clip, own: recall(clip.text) }, plain);
  };

  // ---- dropping files and text ----------------------------------------------
  const textIntoField = (ev: DragEvent): boolean => inField(ev) && !ev.dataTransfer?.types.includes("Files");
  const onDragOver = (ev: DragEvent): void => {
    if (!ev.dataTransfer || textIntoField(ev)) return;
    // Also where nothing can be dropped: the browser would leave the page for the file.
    ev.preventDefault();
    ev.dataTransfer.dropEffect = mode === "view" ? "none" : "copy";
  };
  const onDrop = (ev: DragEvent): void => {
    if (textIntoField(ev)) return;
    ev.preventDefault();
    if (mode === "view") return;
    const clip = clipOf(ev.dataTransfer);
    const pt = paint.clientToPage(ev.clientX, ev.clientY);
    const at = pt ? hitTest(tree, pt.pageIndex, pt.x, pt.y, scope()) : null;
    if (at) setSelection({ anchor: at, focus: at });
    proxy.focus();
    if (clip.files.length > 0) {
      const pictures = clip.files.filter((f) => f.type.startsWith("image/"));
      if (pictures.length < clip.files.length) options.onNotice?.(say("menus.onlyPicturesCanBeDroppedInto"));
      if (pictures.length > 0) void insertImageFiles(pictures);
    } else pasteClip(clip);
  };
  container.addEventListener("dragover", onDragOver);
  container.addEventListener("drop", onDrop);

  // ---- contextual right-click menu -----------------------------------------
  // Composition matrix (sections concatenated, only present targets emitted):
  //   always              → Clipboard (Cut/Copy/Paste)
  //   hyperlink           → Link (Open/Edit/Remove)
  //   image object        → Image (Wrap/Align/Delete)
  //   content control     → Control (Toggle|Choose/Remove)
  //   editable text       → Font, Paragraph, Insert
  //   list paragraph      → List (level up/down, remove)
  //   table cell          → Table (Insert/Delete/Merge/Unmerge)
  //   header/footer band  → Band (Edit / Close)
  let contextMenu: ContextMenuHandle | null = null;
  const closeContextMenu = (): void => {
    contextMenu?.close();
    contextMenu = null;
  };

  // Content-control inspector: gather an SDT's content and show its properties
  // + a faithful preview. Block-level controls render their whole block range
  // (paragraphs, images, tables, blank lines) so the preview mirrors the page;
  // inline controls render just their run slice.
  let sdtInspector: SdtInspectorHandle | null = null;

  /** Plain-text summary of a block list — drives the inspector's empty check,
   *  copy button, and char/paragraph counts. The preview itself is canvas-rendered
   *  by a child document (real fonts/metrics), not an HTML approximation. */
  const blocksSummary = (blocks: Block[]): { text: string; paraCount: number; charCount: number } => {
    let text = "";
    let paraCount = 0;
    let charCount = 0;
    for (const b of blocks) {
      if (b.kind === "paragraph") {
        paraCount++;
        const t = textOfRuns(b.runs);
        charCount += t.length;
        text += t + "\n";
      } else {
        text += (b.kind === "image" ? "[image]" : "[table]") + "\n";
      }
    }
    return { text: text.replace(/\n+$/, ""), paraCount, charCount };
  };

  /** The control's content as model blocks + how it must be committed. Block-level
   *  controls preview/edit their whole top-level block span (paragraphs, images,
   *  tables, blank lines); inline / cell-hosted controls use per-range paragraph
   *  slices. The blocks are rendered by a child document, and read back from the
   *  child editor on Save — no HTML round-trip. */
  type SdtData = SdtInspectorData & { blocks: Block[]; blockLevel: boolean; multiBlock: boolean };
  const sdtInspectorData = (id: string): SdtData | null => {
    const props = doc.sdts?.[id];
    if (!props) return null;
    const ranges = findSdtRanges(doc, id);
    if (ranges.length === 0) {
      return { id, props, text: "", paragraphCount: 0, charCount: 0, blocks: [], blockLevel: false, multiBlock: false };
    }
    const first = ranges[0]!;
    const last = ranges[ranges.length - 1]!;
    const firstBlock = blockById(doc, first.blockId);
    const inlinePartial =
      ranges.length === 1 &&
      firstBlock !== undefined &&
      (first.start > 0 || first.end < textOfRuns(firstBlock.runs).length);
    // Block-level control: its whole top-level block span (images + blank lines
    // between tagged paragraphs survive).
    if (!inlinePartial) {
      const fc = containerOf(doc, first.blockId);
      const lc = containerOf(doc, last.blockId);
      if (fc && lc && fc.where === lc.where) {
        const span = containerBlocks(doc, fc.where).slice(fc.index, lc.index + 1);
        const s = blocksSummary(span);
        return { id, props, text: s.text, paragraphCount: s.paraCount, charCount: s.charCount, blocks: span, blockLevel: true, multiBlock: false };
      }
    }
    // Inline / cell-hosted: one paragraph per tagged range (text only).
    const paras: import("@cw/shared").Paragraph[] = ranges
      .map((rr): import("@cw/shared").Paragraph | null => {
        const block = blockById(doc, rr.blockId);
        return block
          ? { kind: "paragraph", id: `cw-sdt-${rr.blockId}-${rr.start}`, revision: 0, runs: sliceRuns(block.runs, rr.start, rr.end), style: { ...block.style } }
          : null;
      })
      .filter((b): b is import("@cw/shared").Paragraph => b !== null);
    const s = blocksSummary(paras);
    const multiBlock = new Set(ranges.map((r) => r.blockId)).size > 1;
    return { id, props, text: s.text, paragraphCount: s.paraCount, charCount: s.charCount, blocks: paras, blockLevel: false, multiBlock };
  };
  const openSdtInspector = (id: string): void => withSdtInspector(({ showSdtInspector }) => {
    if (destroyed) return;
    const data = sdtInspectorData(id);
    if (!data) return;
    const props = data.props;
    // Editable for unlocked text controls; value-driven (checkbox/dropDown) and
    // locked controls stay read-only.
    const editable =
      !props.lockContent &&
      props.type !== "checkbox" &&
      props.type !== "dropDown";
    sdtInspector?.close();
    // A child document sharing this editor's live styles renders the preview and
    // hosts the canvas-native editor; Save reads the edited blocks straight back.
    const child = createChildDocument({ getStyleContext, makeEditor: makeChildEditor });
    const commit = (blocks: Block[]): boolean => {
      const before = doc;
      const ranges = findSdtRanges(doc, id);
      if (data.blockLevel) {
        // Body/band block-level control: whole-span replacement (objects survive).
        dispatch(replaceSdtBlockSpan(id, blocks));
      } else if (data.multiBlock) {
        // Cell-hosted control spanning several cells: rewrite each range in place.
        dispatch(replaceSdtCellContent(id, ranges.map((_, i) => {
          const b = blocks[i];
          return b && b.kind === "paragraph" ? b.runs : [];
        })));
      } else {
        // True inline control (one paragraph): fragment replacement.
        const paras = blocks.filter((b): b is import("@cw/shared").Paragraph => b.kind === "paragraph");
        const fragment: DocFragment = paras.length
          ? { inline: paras.length === 1, blocks: paras.map((p) => ({ runs: p.runs, style: p.style })) }
          : emptyFragmentLike(id);
        dispatch(replaceSdtContent(id, fragment));
      }
      return doc !== before; // dispatch swapped doc iff the edit applied
    };
    // Edit/preview the content in isolation: a clone with THIS control's marker
    // stripped, so the surface shows plain content (no nested control frame) and
    // can't yield a second copy of the SDT. The commit re-wraps it.
    const editBlocks = stripSdtMarker(data.blocks, id);
    sdtInspector = showSdtInspector(data, {
      surfaces,
      editable,
      // Images only round-trip through the block-level (whole-span) commit path.
      allowImages: editable && data.blockLevel,
      renderPreview: (host) => child.render(host, { kind: "blocks", blocks: editBlocks }),
      mountEditor: (host) => {
        const h = child.mountEditor(host, { kind: "blocks", blocks: editBlocks });
        return {
          getBlocks: (): Block[] => h.getBlocks(),
          insertImage: (bytes, mime, imgOpts) => h.insertImage(bytes, mime, imgOpts),
        };
      },
      onSave: commit,
      onClose: () => child.destroy(),
    });
  });
  /** A one-empty-run fragment carrying the control's base style — used when the
   *  user clears the editable content entirely (there are no paragraphs then). */
  const emptyFragmentLike = (id: string): DocFragment => {
    const r = findSdtRanges(doc, id)[0];
    const block = r ? blockById(doc, r.blockId) : undefined;
    const style = block ? (styleAtRuns(block.runs, r!.start + 1) ?? block.runs[0]?.style) : undefined;
    const para: ParaStyle = block?.style ?? {
      align: "left", lineHeight: 1.5, spaceBeforePx: 0, spaceAfterPx: 0,
      indentFirstLinePx: 0, indentLeftPx: 0,
    };
    const fallbackChar: CharStyle = { ...DEFAULT_CHAR_STYLE };
    return {
      inline: true,
      blocks: [{ runs: [{ text: "", style: style ?? fallbackChar }], style: para }],
    };
  };
  /** Open the field constructor with its result preview rendered by a child
   *  document (the field's result in the document's real font, not plain text). */
  const openFieldConstructor = (
    config: Pick<FieldConstructorOptions, "initial" | "baseStyle" | "references" | "onApply">,
  ): void => withFieldConstructor(({ showFieldConstructor }) => {
    if (destroyed) return;
    const child = createChildDocument({ getStyleContext, makeEditor: makeChildEditor });
    showFieldConstructor({
      surfaces,
      ...config,
      bookmarks: Object.keys(doc.bookmarks ?? {}).filter((name) => !isHiddenBookmark(name)).sort((a, b) => a.localeCompare(b)),
      headings: firstHeadings(),
      renderResult: (host, runs) => child.render(host, { kind: "runs", runs }),
      onClose: () => child.destroy(),
    });
  });
  const firstHeadings = (): (string | undefined)[] => {
    const levelOf = headingLevels(doc);
    const first: (string | undefined)[] = [];
    for (const { runs, style } of paragraphsOf(doc)) {
      const level = levelOf(style.namedStyle);
      if (level) first[level - 1] ||= saidByRuns(runs).replace(/\v/g, " ");
    }
    return first;
  };
  /** Layout-backed PAGEREF page resolver (REF text resolves purely in the command).
   *  Threaded into insert/edit/update so a cross-reference shows a real page. */
  const crossRefResolvers = (): CrossRefResolvers => ({
    pageRef: (bm) => {
      const start = doc.bookmarks?.[bm]?.start.blockId;
      return start ? getPages(doc).find((page) => page.blockIds.includes(start))?.label : undefined;
    },
  });
  /** The innermost content-control id at the caret OR around the selected image —
   *  the single "active control" the ribbon's inspect/remove buttons act on. */
  const activeSdtId = (): string | null => {
    if (selectedObject) {
      const chain = objectSdtChain(selectedObject);
      return chain[chain.length - 1] ?? null;
    }
    const focus = selection?.focus;
    return focus ? sdtAtPosition(doc, focus) : null;
  };

  /** Inspect the active control (ribbon button). Returns false if none. */
  const inspectSdtAtCaret = (): boolean => {
    const id = activeSdtId();
    if (!id || !doc.sdts?.[id]) return false;
    openSdtInspector(id);
    return true;
  };

  const positionWithinSelection = (pos: DocPosition): boolean => {
    if (!selection || isCollapsed(selection)) return false;
    const cmp = comparePositions(tree, selection.anchor, selection.focus, scope());
    const [min, max] = cmp <= 0 ? [selection.anchor, selection.focus] : [selection.focus, selection.anchor];
    return (
      comparePositions(tree, min, pos, scope()) <= 0 &&
      comparePositions(tree, pos, max, scope()) <= 0
    );
  };

  const bandAtPoint = (pt: { pageIndex: number; y: number }, orNew = false): "header" | "footer" | null => {
    const pg = tree.pages[pt.pageIndex];
    if (!pg) return null;
    const band = pt.y < pg.contentTopPx ? "header" : pt.y > pg.contentBottomPx ? "footer" : null;
    return band && (orNew || (pg[`${band}Source`] && pg[band]?.length)) ? band : null;
  };

  /** First caret-capable paragraph of the cell holding `imageId` (so the Table
   *  section's commands, which read the caret's cell, apply to an image's cell). */
  const caretIntoImageCell = (imageId: string): void => {
    const loc = locateImage(doc, imageId);
    if (loc?.kind !== "cell") return;
    const table = doc.blocks[loc.bi] as TableBlock;
    const para = table.rows[loc.ri]!.cells[loc.ci]!.blocks.find((b) => b.kind === "paragraph");
    if (para) {
      selection = { anchor: { blockId: para.id, offset: 0 }, focus: { blockId: para.id, offset: 0 } };
    }
  };

  const listKindOf = (p: import("@cw/shared").Paragraph): "bullet" | "decimal" | null => {
    const ref = p.style.list;
    if (!ref) return null;
    const def = doc.lists?.[ref.listId];
    const level = def?.levels[Math.min(ref.level, def.levels.length - 1)];
    return level?.format === "bullet" ? "bullet" : "decimal";
  };

  // ---- Style Manager -----------------------------------------------------

  let styleMgr: StyleManagerHandle | null = null;
  const openStyleManager = (initialSelection?: { kind: "paragraph" | "character" | "list" | "table"; id: string }): void => {
    if (styleMgr) { styleMgr.refresh(); return; }
    withStyleManager(({ showStyleManager }) => {
      if (destroyed) return;
      styleMgr = showStyleManager({
        surfaces,
        editor: {
          getDocument: () => bare ?? doc,
          dispatch,
          createChild: () => createChildDocument({ getStyleContext, makeEditor: makeChildEditor }),
          focus: () => proxy.focus(),
        },
        ...(initialSelection ? { initialSelection } : {}),
        onClose: () => { styleMgr = null; },
      });
    });
  };

  // ---- Borders & Shading modal -------------------------------------------

  let tableProps: TablePropertiesHandle | null = null;

  /** True when a page point lands within the active rectangular cell selection. */
  const pointInCellSelection = (pt: { pageIndex: number; x: number; y: number }): boolean => {
    if (!cellSelection) return false;
    const hit = hitTestCell(tree, pt.pageIndex, pt.x, pt.y);
    if (!hit || hit.tableId !== cellSelection.tableId) return false;
    const found = findTableById(doc, cellSelection.tableId);
    if (!found) return false;
    const rect = normalizeRect(buildTableGrid(found.table), {
      r0: cellSelection.anchor.row,
      c0: cellSelection.anchor.col,
      r1: cellSelection.focus.row,
      c1: cellSelection.focus.col,
    });
    return hit.row >= rect.r0 && hit.row <= rect.r1 && hit.col >= rect.c0 && hit.col <= rect.c1;
  };

  /** A single-cell selection at the caret's cell (when no rectangular cell
   *  selection is active), so the modal can target the cell the caret sits in. */
  const singleCellAtCaret = (): CellSelection | null => {
    const focus = selection?.focus;
    if (!focus) return null;
    const loc = locateParagraph(doc, focus.blockId);
    if (loc?.kind !== "cell") return null;
    const table = containerListOf(doc, loc.where)[loc.bi];
    if (!table || table.kind !== "table") return null;
    const origin = gridOriginOfCell(buildTableGrid(table), loc.ri, loc.ci);
    if (!origin) return null;
    return { tableId: table.id, anchor: { row: origin.row, col: origin.col }, focus: { row: origin.row, col: origin.col } };
  };

  /** Open a hyperlink editor for the selection: the host's styled popover when
   *  `onEditLink` is wired, else the in-app input dialog. The hook is optional, so
   *  without a fallback the context menu's link entries would be dead for every
   *  embedder that doesn't supply one. `currentUrl` is null when inserting. */
  const editLink = (currentUrl: string | null): void => {
    if (options.onEditLink) {
      options.onEditLink(currentUrl);
      return;
    }
    const inserting = currentUrl === null;
    showInputDialog({
      surfaces,
      title: inserting ? say("menus.insertHyperlink") : say("menus.editHyperlink"),
      label: say("menus.linkUrl"),
      initial: currentUrl ?? "",
      placeholder: "https://example.com",
      okLabel: inserting ? say("common.insert") : say("common.apply"),
      // Emptying the field clears the link, matching Remove Hyperlink.
      onSubmit: (v) => {
        const url = v.trim();
        dispatch(setLinkCmd(url === "" ? null : url));
      },
    });
  };

  /** Seed the modal's border controls from an existing edge, else a 1px black line. */
  const borderSeed = (b: CellBorders | undefined): { color: string; widthPx: number; style: BorderStyleName } => {
    const e = b && (b.top ?? b.right ?? b.bottom ?? b.left);
    return { color: e?.color ?? "#000000", widthPx: e?.widthPx ?? 1, style: e?.style ?? "single" };
  };

  const openTableProperties = (): void => withTableProperties(({ showTableProperties }) => {
    if (destroyed) return;
    const captured = cellSelection ?? singleCellAtCaret();
    if (!captured) return;
    const found = findTableById(doc, captured.tableId);
    if (!found) return;
    const grid = buildTableGrid(withTableLines(found.table));
    const rect = normalizeRect(grid, {
      r0: captured.anchor.row,
      c0: captured.anchor.col,
      r1: captured.focus.row,
      c1: captured.focus.col,
    });
    const topLeft = grid.slots[rect.r0]?.[rect.c0]?.cell;
    const multiCell = rect.r1 > rect.r0 || rect.c1 > rect.c0;
    const seed = borderSeed(topLeft?.borders);
    const anchorRow = found.table.rows[rect.r0];
    const dirRaw = topLeft?.textDirection;
    const textDir: CellTextDir = dirRaw === "tbRl" || dirRaw === "btLr" ? dirRaw : "lrTb";
    tableProps?.close();
    tableProps = showTableProperties(
      {
        color: seed.color,
        widthPx: seed.widthPx,
        style: seed.style,
        shading: topLeft?.shading ?? null,
        rangeLabel: multiCell ? say("menus.selectedCells") : say("menus.oneCell"),
        multiCell,
        tableWidth: found.table.preferredWidth ?? null,
        tableAlign: found.table.align ?? "left",
        vAlign: topLeft?.vAlign ?? "top",
        textDir,
        rowHeight: anchorRow?.props?.height ?? null,
        cantSplit: anchorRow?.props?.cantSplit ?? false,
        repeatHeader: anchorRow?.props?.repeatHeader ?? false,
        tableIndentPx: found.table.indentPx ?? 0,
        hasTableDefaultBorders: !!withTableLines(found.table).defaultBorders,
        tableDefaultShading: found.table.defaultShading ?? null,
        tableDefaultCellMargin: found.table.defaultCellMargin ?? null,
      },
      {
        surfaces,
        applyBorders: (spec, edges) => {
          dispatch(setCellsBordersCmd(spec, edges, captured));
          keepCellSelection(captured); // border edits don't change the grid — keep the highlight
        },
        applyShading: (fill) => {
          dispatch(setCellsShadingCmd(fill, captured));
          keepCellSelection(captured);
        },
        applyTableWidth: (width) => {
          dispatch(setTablePreferredWidthAtSelectionCmd(width));
          keepCellSelection(captured);
        },
        applyTableAlign: (align) => {
          dispatch(setTableAlignAtSelectionCmd(align));
          keepCellSelection(captured);
        },
        applyVAlign: (vAlign) => {
          dispatch(setCellVAlignCmd(vAlign, captured));
          keepCellSelection(captured);
        },
        applyTextDir: (dir) => {
          dispatch(setCellTextDirectionCmd(dir, captured));
          keepCellSelection(captured);
        },
        applyRowHeight: (height) => {
          dispatch(setRowHeightAtSelectionCmd(height, captured));
          keepCellSelection(captured);
        },
        applyRowFlag: (flag, on) => {
          dispatch(setRowPropsCmd({ [flag]: on }, captured));
          keepCellSelection(captured);
        },
        applyTableIndent: (px) => {
          dispatch(setTablePropsAtSelectionCmd({ indentPx: px > 0 ? px : null }));
          keepCellSelection(captured);
        },
        applyTableDefaultBorders: (spec) => {
          const borders: TableBorders | null = spec
            ? { top: spec, right: spec, bottom: spec, left: spec, insideH: spec, insideV: spec }
            : null;
          dispatch(setTablePropsAtSelectionCmd({ defaultBorders: borders }));
          keepCellSelection(captured);
        },
        applyTableDefaultShading: (fill) => {
          dispatch(setTablePropsAtSelectionCmd({ defaultShading: fill }));
          keepCellSelection(captured);
        },
        applyTableDefaultCellMargin: (margin: CellMargin | null) => {
          dispatch(setTablePropsAtSelectionCmd({ defaultCellMargin: margin }));
          keepCellSelection(captured);
        },
      },
    );
  });

  /** Re-assert a cell selection after a property edit that left the grid intact
   *  (afterMutation clears it defensively), so the highlight stays put while the
   *  modal is open. */
  const keepCellSelection = (cs: CellSelection): void => {
    cellSelection = cs;
    refreshSelectionVisuals();
  };

  const buildContextEntries = (pt: { pageIndex: number; x: number; y: number }, byKey: boolean, byFinger = false): MenuEntry[] => {
    const item = (
      label: string,
      onClick: () => void,
      opts: { icon?: string; shortcut?: string; disabled?: boolean; danger?: boolean; feature?: Feature } = {},
    ): MenuEntry => ({ kind: "item", label, onClick, ...opts });
    const sep: MenuEntry = { kind: "sep" };

    const hasSel = (!!selection && !isCollapsed(selection)) || !!cellSelection;
    // A formula in the line, or an object there, is taken as it is pointed at.
    const inLine = hasSel || selectedObject ? null : inlineEquationAt(tree, pt.pageIndex, pt.x, pt.y, scope());
    const canCopy = hasSel || !!selectedObject || !!inLine;
    const copy = (cut = false): void => {
      if (inLine) setSelection({ anchor: { blockId: inLine.blockId, offset: inLine.start }, focus: { blockId: inLine.blockId, offset: inLine.start + 1 } });
      if (byFinger) return void copyByFinger(cut);
      void copySelection(cut).then(() => cut && deleteSelected());
    };
    const thread = options.onReply && review.threads.find((t) => t.status === "open" && caretIn(t.anchor));
    const reply = thread ? [item(say("menus.replyToComment"), () => options.onReply!(thread.id))] : [];

    // View-only (checked dynamically so a runtime switch to view mode applies):
    // only the non-mutating actions (copy text, follow a link).
    if (mode === "view") {
      const url = linkAt(tree, pt.pageIndex, pt.x, pt.y, scope());
      const ro: MenuEntry[] = [
        item(say("common.copy"), () => copy(), { shortcut: "Ctrl+C", disabled: !canCopy }),
      ];
      if (url) ro.push(sep, item(say("menus.openHyperlink"), () => window.open(url, "_blank", "noopener"), { icon: ICONS.link }));
      if (options.commentOnly) ro.push(...reply);
      return ro;
    }

    // The keyboard can't point at a header or footer: it is offered those of the page.
    const bands = (byKey ? [0, Infinity] : [pt.y]).flatMap((y) => bandAtPoint({ pageIndex: pt.pageIndex, y }, true) ?? []);
    const bandItem = (band: "header" | "footer"): MenuEntry =>
      item(bandLabel(band, pt.pageIndex), () => editBand(band, pt.pageIndex));
    const bandItems = activeStory
      ? [sep, item(say("menus.closeHeaderFooter"), () => setStory(null), { shortcut: "Esc" })]
      : bands.length > 0 ? [sep, ...bands.map(bandItem)] : [];

    // Suggesting: don't expose the full editing menu (paste, table/object edits
    // and other structural actions aren't tracked as suggestions in V1 and would
    // mutate the document directly). Offer only the tracking-safe + non-mutating
    // actions — Cut becomes a tracked deletion, plus Comment (Google-Docs style).
    if (mode === "suggest") {
      const url = linkAt(tree, pt.pageIndex, pt.x, pt.y, scope());
      const m: MenuEntry[] = [
        item(say("common.cut"), () => copy(true), { shortcut: "Ctrl+X", disabled: !canCopy }),
        item(say("common.copy"), () => copy(), { shortcut: "Ctrl+C", disabled: !canCopy }),
        sep,
        item(say("menus.comment"), () => startComment(), { icon: ICONS.comment, disabled: !hasSel }),
        ...reply,
      ];
      const cited = citedAtCaret();
      if (cited?.kind === "citation") {
        m.push(sep, item(say("menus.editCitation"), () => openCitation(cited.fieldId), { feature: "citations" }), item(say("menus.removeCitation"), () => dispatch(removeCitationCmd(cited.fieldId)), { danger: true }));
      }
      if (url) m.push(sep, item(say("menus.openHyperlink"), () => window.open(url, "_blank", "noopener"), { icon: ICONS.link }));
      return [...m, ...bandItems];
    }

    const captionItem = (id: string): MenuEntry[] =>
      !activeStory && captionSuggestion(state(), id) ? [item(say("menus.insertCaption"), () => openCaptionDialog(id), { feature: "captions" })] : [];

    const hasCellSel = !!cellSelection;
    const focus = selection?.focus ?? null;
    const para = focus ? blockById(doc, focus.blockId) : undefined;
    const loc = focus ? locateParagraph(doc, focus.blockId) : null;
    // Image-specific menu items key on imgId — only when the selection is an image
    // (an equation selection is handled by its own "Edit/Delete Equation" entries).
    const imgId = selectedObject && locateImage(doc, selectedObject) ? selectedObject : null;
    const imgInCell = imgId ? locateImage(doc, imgId)?.kind === "cell" : false;
    // Shape-specific menu items key on shapeId — only when a drawing shape is the
    // object selection (mirrors imgId; the shape was object-selected on right-click).
    const shapeId = selectedObject && locateShape(doc, selectedObject) ? selectedObject : null;
    const inCell = loc?.kind === "cell" || imgInCell || hasCellSel;
    // The active control: around a selected image, or at the caret.
    const imgSdtChain = imgId ? objectSdtChain(imgId) : [];
    const sdtId = imgId ? imgSdtChain[imgSdtChain.length - 1] ?? null : focus ? sdtAtPosition(doc, focus) : null;
    const linkUrl = linkAt(tree, pt.pageIndex, pt.x, pt.y, scope());

    const entries: MenuEntry[] = [];

    // Clipboard — always.
    entries.push(
      item(say("common.cut"), () => copy(true), {
        shortcut: "Ctrl+X",
        disabled: !canCopy || sdtBlocksEdit(),
      }),
      item(say("common.copy"), () => copy(), { shortcut: "Ctrl+C", disabled: !canCopy }),
      item(say("common.paste"), () => void pasteFromClipboard(false, byFinger), { shortcut: "Ctrl+V", disabled: sdtBlocksEdit() }),
      item(say("menus.pasteWithoutFormatting"), () => void pasteFromClipboard(true, byFinger), { shortcut: "Ctrl+Shift+V", disabled: sdtBlocksEdit() }),
    );

    // Comment on the selection (edit mode has no floating chip — suggest mode does).
    entries.push(sep, item(say("menus.comment"), () => startComment(), { icon: ICONS.comment, disabled: !hasSel }), ...reply);

    // Styles — open the manager, seeded to the caret paragraph's style.
    {
      const styleId = para?.kind === "paragraph" ? para.style.namedStyle : undefined;
      entries.push(item(say("menus.styles"), () => openStyleManager(styleId ? { kind: "paragraph", id: styleId } : undefined), { icon: ICONS.stylePencil }));
    }

    // Link.
    if (linkUrl) {
      entries.push(
        sep,
        item(say("menus.openHyperlink"), () => window.open(linkUrl, "_blank", "noopener"), { icon: ICONS.link }),
        item(say("menus.editHyperlink2"), () => editLink(linkUrl)),
        item(say("menus.removeHyperlink"), () => dispatch(setLinkCmd(null)), { danger: true }),
      );
    }

    // Field — regenerate a TOC (Word's F9) or refresh a custom field from the host
    // via the resolveField hook (parse its OOXML, splice in as the new result).
    const field = focus ? fieldAtBlock(doc, focus.blockId) : null;
    const within = focus ? fieldAtPosition(doc, focus) : null;
    const resolvable = [within ? doc.fields?.[within] : undefined, field?.kind === "custom" ? field.def : undefined].find((def) => def && !def.spec && isHostField(def.instruction));
    if (field?.kind === "toc" && field.tocId !== undefined) {
      const { tocId } = field;
      entries.push(
        sep,
        item(say("menus.updateList"), () => dispatch(updateCaptionListCmd(tocId))),
        item(say("menus.deleteList"), () => dispatch(removeCaptionListCmd(tocId)), { danger: true, disabled: options.takesCaptionLists?.() === false }),
      );
    } else if (field?.kind === "toc") {
      entries.push(
        sep,
        item(say("menus.updateContents"), openContentsUpdate),
        item(say("menus.tableOfContentsOptions"), () =>
          withTocProperties(({ showTocProperties }) => {
            if (destroyed) return;
            showTocProperties({
              surfaces,
              initial: parseTocInstruction(doc.tocInstruction ?? ' TOC \\o "1-3" \\h \\z '),
              onApply: (sw) => dispatch(setTocSwitchesCmd(sw)),
            });
          }),
        ),
      );
    } else if (resolvable) {
      const def = resolvable;
      const resolve = options.resolveField;
      entries.push(
        sep,
        item(
          say("menus.updateField", { name: def.name }),
          () => {
            if (!resolve) return;
            void (async () => {
              try {
                const result = await resolve({
                  fieldId: def.id,
                  name: def.name,
                  instruction: def.instruction,
                  ...(options.docId ? { docId: options.docId } : {}),
                });
                const blocks = await fieldResultToBlocks(result);
                if (blocks.length > 0) dispatch(replaceFieldResultCmd(def.id, blocks));
              } catch (err) {
                console.error("resolveField failed", err);
              }
            })();
          },
          { disabled: !resolve },
        ),
      );
    }

    // Inline built-in field (PAGE/NUMPAGES/DATE/TIME/IF) at the caret — edit its
    // definition in the constructor, or recompute its result (Word's F9).
    const caretStyle = (pos: { blockId: string; offset: number }): CharStyle => {
      const b = blockById(doc, pos.blockId);
      const s = b ? styleAtRuns(b.runs, pos.offset) ?? b.runs[0]?.style : undefined;
      if (s) return s;
      for (const blk of doc.blocks) if (blk.kind === "paragraph" && blk.runs[0]) return blk.runs[0]!.style;
      return { fontFamily: "Arial, sans-serif", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000000" };
    };
    const inlineFieldId = focus ? fieldAtPosition(doc, focus) : null;
    const inlineFieldDef = inlineFieldId ? doc.fields?.[inlineFieldId] : undefined;
    const cited = citedAtCaret();
    if (cited) {
      entries.push(sep);
      if (cited.kind === "citation") {
        entries.push(item(say("menus.editCitation"), () => openCitation(cited.fieldId), { feature: "citations" }));
        if (cited.tag) entries.push(item(say("menus.openSource"), () => openSources(cited.tag), { feature: "citations" }));
        entries.push(item(say("menus.removeCitation"), () => dispatch(removeCitationCmd(cited.fieldId)), { danger: true }));
      } else {
        entries.push(
          item(cited.all ? say("menus.listOnlyCitedSources") : say("menus.listAllSources"), () => dispatch(setBibliographyCmd(cited.blockId, !cited.all)), { feature: "citations" }),
          ...(cited.order === "cited" ? [item(say("menus.numberByAlphabet"), () => dispatch(setCitationOrderCmd("alphabet")), { feature: "citations" })]
            : cited.order ? [item(say("menus.numberAsCited"), () => dispatch(setCitationOrderCmd("cited")), { feature: "citations" })] : []),
          item(say("menus.sources"), () => openSources(), { feature: "citations" }),
        );
      }
    } else if (isMergeField(inlineFieldDef)) {
      // Filled in for each recipient: nothing here to set or to update.
    } else if (focus && inlineFieldDef?.kind === "builtin" && inlineFieldDef.spec) {
      const def = inlineFieldDef;
      const spec = def.spec!;
      const f = focus;
      const target = "bookmark" in spec ? spec.bookmark : undefined;
      if (target !== undefined && resolveAnchorTarget(target, null)) {
        entries.push(sep, item(say("menus.goToReference"), () => goToAnchor(target, null), { shortcut: "Ctrl+Click" }));
      }
      if (spec.type !== "SEQ" && !(spec.type === "STYLEREF" && spec.number) && spec.type !== "NOTEREF" && (target === undefined || !isHiddenBookmark(target))) {
        entries.push(sep, item(say("menus.editField", { name: def.name }), () =>
          openFieldConstructor({ initial: spec, baseStyle: caretStyle(f), onApply: (s) => dispatch(editFieldCmd(def.id, s, crossRefResolvers())) }),
        isReference(spec.type) ? { feature: "captions" } : {}));
      }
      if (spec.type !== "PAGE" && spec.type !== "NUMPAGES" && !isDerivedField(spec)) {
        entries.push(item(say("menus.updateField", { name: def.name }), () => dispatch(updateFieldCmd(def.id, crossRefResolvers()))));
      }
    } else if (focus) {
      entries.push(
        sep,
        item(say("menus.insertField"), () =>
          openFieldConstructor({
            baseStyle: caretStyle(focus),
            references: features.on("captions"),
            onApply: (s) => {
              const insert = (): void => dispatch(insertFieldCmd(s, crossRefResolvers(), s.type === "DATE" ? ownLocale() : undefined));
              if (isReference(s.type)) features.using("captions", () => doc, insert);
              else insert();
            },
          }),
        ),
        item(say("menus.insertCrossReference"), () => openCrossReferenceDialog(), { feature: "captions" }),
      );
    }

    // Custom block under the pointer — a registered block type. Select it and
    // offer Delete (blocks are atomic objects, like an equation).
    const customHit = hitTestCustom(objects(), pt.pageIndex, pt.x, pt.y);
    if (customHit) {
      // The block is already object-selected by the right-click handler (via
      // hitTestSelectableObject) before the menu is built — this is just the entry.
      const cid = customHit.blockId;
      entries.push(sep, item(say("common.delete"), () => { selectObject(null); dispatch(removeBlockObject(cid)); }, { danger: true }));
    }

    // Display equation under the pointer — edit its MathML in the equation editor.
    const eqHit = hitTestEquation(objects(), pt.pageIndex, pt.x, pt.y);
    if (eqHit) {
      // Container-aware: equations imported into table cells or header/footer
      // bands resolve too (doc.blocks.find would only catch top-level body ones).
      const eqBlock = locateEquation(doc, eqHit.blockId)?.block;
      if (eqBlock) {
        const blk = eqBlock;
        entries.push(
          sep,
          item(say("menus.editEquation"), () =>
            withEquationEditor(({ showEquationEditor }) =>
              showEquationEditor({
                surfaces,
                editing: true,
                initialDisplay: true, // a display-equation block
                initial: blk.equation,
                onApply: (eq) => dispatch(editEquationCmd(blk.id, eq)),
              }),
            ),
          ),
          {
            kind: "submenu",
            label: say("menus.align"),
            icon: ICONS.alignCenter,
            items: [
              { kind: "item", label: say("common.left"), icon: ICONS.alignLeft, onClick: () => dispatch(setEquationAlignCmd(blk.id, "left")) },
              { kind: "item", label: say("common.center"), icon: ICONS.alignCenter, onClick: () => dispatch(setEquationAlignCmd(blk.id, "center")) },
              { kind: "item", label: say("common.right"), icon: ICONS.alignRight, onClick: () => dispatch(setEquationAlignCmd(blk.id, "right")) },
            ],
          },
          ...(canNumberEquation(blk.id) ? [item(say("menus.numberThisEquation"), () => { selectObject(null); numberEquation(blk.id); }, { feature: "captions" })] : []),
          item(say("menus.deleteEquation"), () => { selectObject(null); dispatch(removeBlockObject(blk.id)); }, { danger: true }),
        );
      }
    } else {
      // Inline equation under the pointer — match the whole equation BOX (not a
      // caret offset, which only resolves on one half), then read the equation
      // from the run AT that index.
      const eqInline = inlineEquationAt(tree, pt.pageIndex, pt.x, pt.y, scope());
      const pblk = eqInline ? blockById(doc, eqInline.blockId) : undefined;
      const eqStyle = eqInline && pblk?.kind === "paragraph" ? styleOfCharAt(pblk.runs, eqInline.start) : undefined;
      if (eqInline && eqStyle?.equation) {
        const off = eqInline.start;
        const blockId = eqInline.blockId;
        const equation = eqStyle.equation;
        if (equation.object) entries.push(sep, item(say("menus.delete", { what: mathToPlainText(equation.root) }), () => dispatch(removeInlineEquationCmd(blockId, off)), { danger: true }));
        else entries.push(
          sep,
          item(say("menus.editEquation"), () =>
            withEquationEditor(({ showEquationEditor }) =>
              showEquationEditor({
                surfaces,
                editing: true,
                initialDisplay: false, // an inline equation — don't flip it to display
                initial: equation,
                onApply: (eq) => dispatch(editInlineEquationCmd(blockId, off, eq)),
              }),
            ),
          ),
          item(say("menus.deleteEquation"), () => dispatch(removeInlineEquationCmd(blockId, off)), { danger: true }),
        );
      }
    }

    // Image.
    if (imgId) {
      entries.push(
        sep,
        {
          kind: "submenu",
          label: say("menus.wrapText"),
          icon: ICONS.wrapSquare,
          items: [
            { kind: "item", label: say("menus.inLineWithText"), icon: ICONS.wrapInline, onClick: () => dispatch(setImageProps(imgId, { wrap: "block", align: "center", anchor: null })) },
            { kind: "item", label: say("menus.square"), icon: ICONS.wrapSquare, onClick: () => dispatch(setImageProps(imgId, { wrap: "square", align: "left", anchor: null })) },
            { kind: "sep" },
            { kind: "item", label: say("menus.behindText"), onClick: () => dispatch(setImageLayer(imgId, true)) },
            { kind: "item", label: say("menus.inFrontOfText"), onClick: () => dispatch(setImageLayer(imgId, false)) },
          ],
        },
        {
          kind: "submenu",
          label: say("menus.align"),
          icon: ICONS.alignLeft,
          items: [
            { kind: "item", label: say("common.left"), icon: ICONS.alignLeft, onClick: () => dispatch(setImageProps(imgId, { align: "left" })) },
            { kind: "item", label: say("common.center"), icon: ICONS.alignCenter, onClick: () => dispatch(setImageProps(imgId, { align: "center" })) },
            { kind: "item", label: say("common.right"), icon: ICONS.alignRight, onClick: () => dispatch(setImageProps(imgId, { align: "right" })) },
          ],
        },
        item(say("menus.crop"), () => enterCropMode(imgId)),
        ...(locateImage(doc, imgId)?.image.crop ? [item(say("menus.resetCrop"), () => dispatch(setImageCropCmd(imgId, null)))] : []),
        item(say("menus.altText"), () => editAltText(imgId)),
        ...captionItem(imgId),
        item(say("menus.bringToFront"), () => dispatch(bringImageToFront(imgId))),
        item(say("menus.sendToBack"), () => dispatch(sendImageToBack(imgId))),
        item(say("menus.wrapInContentControl"), () => dispatch(wrapImageInContentControl(imgId, "richText", { alias: "Text" })), { icon: ICONS.sdtText }),
        item(say("menus.deleteImage"), () => {
          selectObject(null);
          dispatch(deleteImage(imgId));
        }, { icon: ICONS.image, danger: true }),
      );
    }

    // Drawing shape — mirrors the image menu (Fill / Outline / Wrap Text / Align /
    // z-order / Delete). Fill & Outline reach the host's shared colour popovers via
    // the onShapeFill/OutlineMenu hooks, so every surface (ribbon / floating toolbar /
    // menu) exposes them (issue #244 C1).
    if (shapeId) {
      entries.push(
        sep,
        ...(options.onShapeFillMenu ? [item(say("menus.fill"), () => options.onShapeFillMenu!(), { icon: ICONS.shapeFill })] : []),
        ...(options.onShapeOutlineMenu ? [item(say("menus.outline"), () => options.onShapeOutlineMenu!(), { icon: ICONS.outline })] : []),
        {
          kind: "submenu",
          label: say("menus.wrapText"),
          icon: ICONS.wrapSquare,
          items: [
            { kind: "item", label: say("menus.inLineWithText"), icon: ICONS.wrapInline, onClick: () => dispatch(setShapeProps(shapeId, { wrap: "block", align: "center", anchor: null })) },
            { kind: "item", label: say("menus.square"), icon: ICONS.wrapSquare, onClick: () => dispatch(setShapeProps(shapeId, { wrap: "square", align: "left", anchor: null })) },
            { kind: "sep" },
            // Layer-vs-text — distinct from the "Bring to Front / Send to Back" z-order
            // items below (relabelled "Move …" to disambiguate the two, issue #244 C2).
            { kind: "item", label: say("menus.moveBehindText"), icon: ICONS.behindText, onClick: () => dispatch(setShapeLayer(shapeId, true)) },
            { kind: "item", label: say("menus.moveInFrontOfText"), icon: ICONS.inFrontText, onClick: () => dispatch(setShapeLayer(shapeId, false)) },
          ],
        },
        {
          kind: "submenu",
          label: say("menus.align"),
          icon: ICONS.alignLeft,
          items: [
            { kind: "item", label: say("common.left"), icon: ICONS.alignLeft, onClick: () => dispatch(setShapeProps(shapeId, { align: "left" })) },
            { kind: "item", label: say("common.center"), icon: ICONS.alignCenter, onClick: () => dispatch(setShapeProps(shapeId, { align: "center" })) },
            { kind: "item", label: say("common.right"), icon: ICONS.alignRight, onClick: () => dispatch(setShapeProps(shapeId, { align: "right" })) },
          ],
        },
        // Add / edit the text box body — top-level shapes only. A cell-nested shape's
        // text box stays read-only (#219/#230/#235): rather than silently omitting the
        // entry (double-click just did nothing, with no explanation — F4), show it
        // DISABLED with the reason so the limitation is discoverable.
        ...(locateShape(doc, shapeId)?.kind === "top"
          ? [item(shapeHasEditableText(shapeId) ? say("menus.editText") : say("menus.addText"), () => startShapeText(shapeId), { icon: ICONS.shapeRect })]
          : [item(say("menus.noTextInCellShape"), () => {}, { icon: ICONS.shapeRect, disabled: true })]),
        // F5 group authoring (issue #244): Group when ≥2 shapes are selected;
        // Ungroup when this shape is a group container.
        ...(canGroupSelection() ? [item(say("menus.group"), () => groupSelectedShapes(), { icon: ICONS.group })] : []),
        ...(locateShape(doc, shapeId)?.block.group ? [item(say("menus.ungroup"), () => ungroupSelectedShape(), { icon: ICONS.ungroup })] : []),
        item(say("menus.altText"), () => editAltText(shapeId)),
        ...captionItem(shapeId),
        item(say("menus.bringToFront"), () => dispatch(bringShapeToFront(shapeId))),
        item(say("menus.sendToBack"), () => dispatch(sendShapeToBack(shapeId))),
        // Numeric size/position/rotation authoring — only when the host wired the
        // dialog hook (B2). The shape is already object-selected on right-click.
        ...(options.onEditShapeSizePosition
          ? [item(say("menus.sizePosition"), () => options.onEditShapeSizePosition?.(), { icon: ICONS.ruler })]
          : []),
        item(say("menus.deleteShape"), () => {
          selectObject(null);
          dispatch(removeBlockObject(shapeId));
        }, { danger: true }),
      );
    }

    // Content control.
    if (sdtId) {
      const props = doc.sdts?.[sdtId];
      if (props) {
        entries.push(sep);
        if (props.type === "checkbox") {
          entries.push(item(say("menus.toggleCheckBox"), () => dispatch(toggleSdtCheckbox(sdtId)), { icon: ICONS.sdtCheckbox }));
        }
        if ((props.type === "dropDown" || props.type === "comboBox") && (props.listItems?.length ?? 0) > 0) {
          entries.push({
            kind: "submenu",
            label: say("menus.chooseItem"),
            icon: ICONS.sdtDropdown,
            items: props.listItems!.map((li) => ({ kind: "item", label: li.display, onClick: () => dispatch(setSdtContent(sdtId, li.display)) })),
          });
        }
        entries.push(
          item(say("menus.propertiesEditContent"), () => openSdtInspector(sdtId), { icon: ICONS.sdtText }),
        );
        if (!props.lockControl) {
          entries.push(item(say("menus.removeContentControl"), () => dispatch(removeContentControl(sdtId, false)), { icon: ICONS.sdtRemove, danger: true }));
        }
      }
    }

    // Text formatting — not for a selected image.
    if (!imgId && focus) {
      entries.push(
        sep,
        item(say("common.bold"), () => toggleStyle("bold"), { shortcut: "Ctrl+B" }),
        item(say("common.italic"), () => toggleStyle("italic"), { shortcut: "Ctrl+I" }),
        item(say("common.underline"), () => toggleStyle("underline"), { shortcut: "Ctrl+U" }),
        {
          kind: "submenu",
          label: say("menus.alignment"),
          icon: ICONS.alignLeft,
          items: [
            { kind: "item", label: say("common.left"), icon: ICONS.alignLeft, onClick: () => dispatch(setAlignment("left")) },
            { kind: "item", label: say("common.center"), icon: ICONS.alignCenter, onClick: () => dispatch(setAlignment("center")) },
            { kind: "item", label: say("common.right"), icon: ICONS.alignRight, onClick: () => dispatch(setAlignment("right")) },
            { kind: "item", label: say("common.justify"), icon: ICONS.alignJustify, onClick: () => dispatch(setAlignment("justify")) },
          ],
        },
        item(say("menus.bullets"), () => dispatch(toggleList("bullet")), { icon: ICONS.bullets }),
        item(say("menus.numbering"), () => dispatch(toggleList("decimal")), { icon: ICONS.numbering }),
        sep,
        item(say("menus.insertHyperlink2"), () => editLink(null), { icon: ICONS.link }),
        {
          kind: "submenu",
          label: say("menus.insertContentControl"),
          icon: ICONS.sdtText,
          items: (["richText", "checkbox", "dropDown", "date"] as SdtType[]).map((type) => ({
            kind: "item" as const,
            label: (
              { richText: say("menus.richText"), checkbox: say("menus.checkBox"), dropDown: say("menus.dropDownList"), date: say("menus.datePicker") } as Record<string, string>
            )[type] ?? type,
            onClick: () => {
              const props: Parameters<typeof insertContentControl>[1] =
                type === "dropDown"
                  ? { listItems: (isUkrainian(doc) ? ["Елемент 1", "Елемент 2"] : ["Item 1", "Item 2"]).map((i) => ({ display: i, value: i })) }
                  : type === "date"
                    ? { dateFormat: "M/d/yyyy" }
                    : {};
              dispatch(insertContentControl(type, props));
            },
          })),
        },
      );
    }

    // List.
    if (!imgId && para?.style.list) {
      const kind = listKindOf(para) ?? "bullet";
      entries.push(
        sep,
        item(say("menus.increaseListLevel"), () => dispatch(changeListLevel(1))),
        item(say("menus.decreaseListLevel"), () => dispatch(changeListLevel(-1))),
        item(say("menus.removeList"), () => dispatch(toggleList(kind)), { danger: true }),
      );
    }

    // Table.
    if (inCell) {
      entries.push(
        sep,
        {
          kind: "submenu",
          label: say("common.insert"),
          icon: ICONS.rowBelow,
          items: [
            { kind: "item", label: say("menus.rowAbove"), icon: ICONS.rowAbove, onClick: () => dispatch(insertTableRowCmd("above")) },
            { kind: "item", label: say("menus.rowBelow"), icon: ICONS.rowBelow, onClick: () => dispatch(insertTableRowCmd("below")) },
            { kind: "item", label: say("menus.columnLeft"), icon: ICONS.colLeft, onClick: () => dispatch(insertTableColumnCmd("left")) },
            { kind: "item", label: say("menus.columnRight"), icon: ICONS.colRight, onClick: () => dispatch(insertTableColumnCmd("right")) },
          ],
        },
        {
          kind: "submenu",
          label: say("common.delete"),
          icon: ICONS.deleteRow,
          items: [
            { kind: "item", label: say("menus.row"), icon: ICONS.deleteRow, danger: true, onClick: () => dispatch(deleteTableRowCmd()) },
            { kind: "item", label: say("menus.column"), icon: ICONS.deleteCol, danger: true, onClick: () => dispatch(deleteTableColumnCmd()) },
            { kind: "item", label: say("menus.table"), icon: ICONS.deleteTable, danger: true, onClick: () => dispatch(deleteTableCmd()) },
          ],
        },
        item(say("menus.mergeCells"), () => dispatch(mergeCellsCmd()), { icon: ICONS.mergeCells, disabled: !hasSel && !hasCellSel }),
        item(say("menus.unmergeCell"), () => dispatch(unmergeCellCmd()), { icon: ICONS.unmergeCells }),
        (() => {
          const captured = cellSelection ?? singleCellAtCaret();
          const tbl = captured ? findTableById(doc, captured.tableId)?.table : undefined;
          const curMode = tbl?.widthMode ?? "fixed";
          const pref = tbl?.preferredWidth;
          const curAlign = tbl?.align ?? "left";
          const check = (label: string, active: boolean): string => (active ? `${label} ✓` : label);
          const fit = (label: string, mode: "fixed" | "autofitContents" | "autofitWindow"): MenuEntry => ({
            kind: "item",
            label: check(label, curMode === mode),
            onClick: () => dispatch(setTableWidthModeAtSelectionCmd(mode)),
          });
          // Quick width presets (percent of the page); the dialog offers free-form values.
          const widthItem = (label: string, value: number | null): MenuEntry => ({
            kind: "item",
            label: check(
              label,
              value === null ? !pref : pref?.type === "pct" && Math.round(pref.value) === value,
            ),
            onClick: () =>
              dispatch(setTablePreferredWidthAtSelectionCmd(value === null ? null : { type: "pct", value })),
          });
          const alignItem = (label: string, a: "left" | "center" | "right"): MenuEntry => ({
            kind: "item",
            label: check(label, curAlign === a),
            onClick: () => dispatch(setTableAlignAtSelectionCmd(a)),
          });
          return {
            kind: "submenu",
            label: say("menus.autofitSize"),
            icon: ICONS.table,
            items: [
              fit(say("menus.autofitToContents"), "autofitContents"),
              fit(say("menus.autofitToWindow"), "autofitWindow"),
              fit(say("menus.fixedColumnWidth"), "fixed"),
              sep,
              widthItem(say("menus.width25"), 25),
              widthItem(say("menus.width50"), 50),
              widthItem(say("menus.width75"), 75),
              widthItem(say("menus.widthFullPage"), null),
              sep,
              alignItem(say("menus.alignLeft"), "left"),
              alignItem(say("menus.alignCenter"), "center"),
              alignItem(say("menus.alignRight"), "right"),
            ],
          } as MenuEntry;
        })(),
        sep,
        item(say("menus.bordersShading"), () => openTableProperties(), { icon: ICONS.borders }),
        ...(loc?.kind === "cell" && loc.where === "body" ? captionItem(doc.blocks[loc.bi]!.id) : []),
        // Quick cell vAlign + row toggles (issue #86); the dialog has the full set.
        (() => {
          const captured = cellSelection ?? singleCellAtCaret();
          const found = captured ? findTableById(doc, captured.tableId) : undefined;
          let curVAlign: "top" | "center" | "bottom" = "top";
          if (found && captured) {
            const g = buildTableGrid(found.table);
            const r = normalizeRect(g, { r0: captured.anchor.row, c0: captured.anchor.col, r1: captured.focus.row, c1: captured.focus.col });
            curVAlign = g.slots[r.r0]?.[r.c0]?.cell.vAlign ?? "top";
          }
          const check = (label: string, active: boolean): string => (active ? `${label} ✓` : label);
          const vItem = (label: string, a: "top" | "center" | "bottom"): MenuEntry => ({
            kind: "item",
            label: check(label, curVAlign === a),
            onClick: () => dispatch(setCellVAlignCmd(a, captured)),
          });
          return {
            kind: "submenu",
            label: say("menus.cellAlignment"),
            icon: ICONS.alignLeft,
            items: [vItem(say("menus.alignTop"), "top"), vItem(say("menus.alignMiddle"), "center"), vItem(say("menus.alignBottom"), "bottom")],
          } as MenuEntry;
        })(),
        (() => {
          const captured = cellSelection ?? singleCellAtCaret();
          const found = captured ? findTableById(doc, captured.tableId) : undefined;
          let cantSplit = false;
          let repeatHeader = false;
          if (found && captured) {
            const g = buildTableGrid(found.table);
            const r = normalizeRect(g, { r0: captured.anchor.row, c0: captured.anchor.col, r1: captured.focus.row, c1: captured.focus.col });
            const row = found.table.rows[r.r0];
            cantSplit = row?.props?.cantSplit ?? false;
            repeatHeader = row?.props?.repeatHeader ?? false;
          }
          const check = (label: string, active: boolean): string => (active ? `${label} ✓` : label);
          return {
            kind: "submenu",
            label: say("menus.row"),
            icon: ICONS.rowBelow,
            items: [
              { kind: "item", label: check(say("menus.keepRowTogether"), cantSplit), onClick: () => dispatch(setRowPropsCmd({ cantSplit: !cantSplit }, captured)) },
              { kind: "item", label: check(say("menus.repeatAsHeaderRow"), repeatHeader), onClick: () => dispatch(setRowPropsCmd({ repeatHeader: !repeatHeader }, captured)) },
              { kind: "sep" },
              { kind: "item", label: say("menus.tableProperties"), onClick: () => openTableProperties() },
            ],
          } as MenuEntry;
        })(),
        (() => {
          const captured = cellSelection ?? singleCellAtCaret();
          const curStyleId = captured ? findTableById(doc, captured.tableId)?.table.styleId : undefined;
          const styleItems: MenuEntry[] = Object.values(doc.tableStyles ?? {}).map((ts) => ({
            kind: "item",
            label: ts.id === curStyleId ? `${styleTitle(ts.name)} ✓` : styleTitle(ts.name),
            onClick: () => dispatch(applyTableStyle(ts.id)),
          }));
          return {
            kind: "submenu",
            label: say("menus.tableStyle"),
            icon: ICONS.stylePencil,
            items: [
              ...(styleItems.length > 0 ? [...styleItems, { kind: "sep" } as MenuEntry] : []),
              { kind: "item", label: say("menus.newTableStyle"), onClick: () => openStyleManager(curStyleId ? { kind: "table", id: curStyleId } : undefined) },
              { kind: "item", label: say("menus.manageStyles"), onClick: () => openStyleManager(curStyleId ? { kind: "table", id: curStyleId } : undefined) },
            ],
          } as MenuEntry;
        })(),
      );
    }

    return [...entries, ...bandItems];
  };

  /** Resolve an in-document anchor (TOC entry / cross-ref) to a target block
   *  via the modeled bookmarks (docx w:bookmarkStart). */
  const resolveAnchorTarget = (anchorName: string, _fromBlockId: string | null): string | null => {
    const target = doc.bookmarks?.[anchorName]?.start.blockId;
    return target && blockById(doc, target) ? target : null;
  };

  const goToAnchor = (anchorName: string, fromBlockId: string | null): void => {
    const target = resolveAnchorTarget(anchorName, fromBlockId);
    if (!target) return;
    setSelection({ anchor: { blockId: target, offset: 0 }, focus: { blockId: target, offset: 0 } });
    const rect = caretRect(tree, { blockId: target, offset: 0 });
    // With what is above it: a caption is under its picture.
    if (rect) paint.ensureVisible(rect, isHiddenBookmark(anchorName) ? "center" : undefined);
  };

  /** Imported TOC entries keep their pre-calculated page numbers; this rewrites
   *  each to the target heading's CURRENT page (from the live layout). An entry
   *  is "label <tab> number" with an in-document anchor link to its heading. */
  const recalculateToc = (): number => {
    const before = doc;
    // Where the layout gives the number, only the text can be out of date.
    dispatch(updateTocTextCmd());
    const updated = doc.blocks.filter((b) => isContentsEntry(b) && !before.blocks.includes(b)).length;
    return updatePageNumbers() + updated;
  };

  const updatePageNumbers = (): number => {
    // The page-number mapping lives in the shared, headless core (also used by the
    // backend recalc route). The editor owns only the dispatch wrapping so the
    // rewrite is undoable and replays to collaborators.
    const edits = computeTocEdits(doc, ownPages());
    if (edits.length === 0) return 0;

    dispatch((state) => {
      const ops: import("@cw/shared").Op[] = [];
      for (const e of edits) {
        const block = blockById(state.doc, e.blockId);
        if (!block) continue;
        // Re-resolve style against current state for collab-safety, else the
        // style captured by the core (against the laid-out doc).
        const style = styleAtRuns(block.runs, e.start) ?? e.style;
        ops.push({ type: "deleteRange", blockId: e.blockId, start: e.start, end: e.end });
        ops.push({ type: "insertText", at: { blockId: e.blockId, offset: e.start }, text: e.text, ...(style ? { style } : {}) });
      }
      return { ops, selectionAfter: state.selection, origin: "command" };
    });
    return edits.length;
  };

  const openContentsUpdate = (): void => {
    if (mode === "view") return;
    if (!doc.blocks.some((b) => b.kind === "paragraph" && b.style.tocEntry)) return options.onNotice?.(say("menus.thisDocumentHasNoContentsYet"));
    if (updateContentsCmd()(state()) === null && computeTocEdits(doc, ownPages()).length === 0) return options.onNotice?.(say("menus.theContentsAreUpToDate"));
    withOutdatedDialog(({ openUpdateContentsDialog }) => {
      if (destroyed) return;
      openUpdateContentsDialog({
        surfaces,
        anew: listsFileAnew(state()),
        onEverything: () => {
          dispatch(updateContentsCmd());
          updatePageNumbers();
          proxy.focus();
        },
        onNumbers: () => {
          updatePageNumbers();
          proxy.focus();
        },
      });
    });
  };

  const referenceDialogHost = {
    surfaces,
    state: () => state(),
    dispatch: (cmd: Command) => features.using("captions", () => doc, () => dispatch(cmd)),
    focus: () => proxy.focus(),
    pageOf: (blockId: string): string | undefined => {
      const pages = ownPages();
      const rect = caretRect(pages, { blockId, offset: 0 });
      return rect ? pages.pages[rect.pageIndex]!.label : undefined;
    },
  };
  /** Ask for a caption for this object, or for the selected one, or for what the caret is in. */
  const openCaptionDialog = (objectId: string | null = selectedObject): void => {
    if (mode === "view" || onlyInText("caption")) return;
    withReferenceDialogs((d) => d.showCaptionDialog(referenceDialogHost, objectId));
  };
  const openCrossReferenceDialog = (): void => {
    if (mode === "view") return;
    withReferenceDialogs((d) => d.showCrossReferenceDialog(referenceDialogHost));
  };
  const canNumberEquation = (blockId: string): boolean =>
    features.on("captions") && !equationHasNumber(doc, blockId) && numberEquationCmd(blockId)(state()) !== null;
  const numberEquation = (blockId: string): void => features.using("captions", () => doc, () => dispatch(numberEquationCmd(blockId)));

  const editAltText = (blockId: string): void => {
    const img = locateImage(doc, blockId)?.image;
    const shape = img ? null : locateShape(doc, blockId)?.block;
    if (!img && !shape) return;
    showInputDialog({
      surfaces,
      title: say("menus.altText2"),
      label: say("menus.altTextLabel"),
      initial: (img ?? shape)!.alt ?? "",
      onSubmit: (value) => {
        const alt = value.trim() || null;
        dispatch(img ? setImageProps(blockId, { alt }) : setShapeProps(blockId, { alt }));
        proxy.focus();
      },
    });
  };

  const selectionAnchorRect = (): { left: number; top: number; width: number; height: number } | null => {
    if (!selection) return null;
    if (isCollapsed(selection)) {
      const c = caretRect(tree, selection.focus, scope());
      return c ? pageRectToClient(c.pageIndex, c.x, c.y, 0, c.height) : null;
    }
    // selectionRects walks entries in document order, so the first rect is the
    // selection's start line — where Word anchors the mini-toolbar.
    const rects = selectionRects(tree, selection, scope());
    const first = rects[0];
    return first ? pageRectToClient(first.pageIndex, first.x, first.y, first.width, first.height) : null;
  };

  /** Whether a word is in a control that must not be edited. */
  const isLocked = (para: Paragraph, word: Word): boolean => {
    let at = 0;
    const inside = para.runs.filter((r) => {
      const start = at;
      at += r.text.length;
      return start < word.end && at > word.start;
    });
    return [...(para.sdtPath ?? []), ...inside.flatMap((r) => r.style.sdtPath ?? [])].some((id) => {
      const props = doc.sdts?.[id];
      return props?.lockContent === true || props?.type === "dropDown";
    });
  };

  /** Put a correction in a misspelled word's place, unless its paragraph changed meanwhile:
   *  the same word may then stand elsewhere. */
  const correctWord =
    (word: Word & { blockId: string; para: Paragraph }, text: string): Command =>
    (state) => {
      const para = blockById(state.doc, word.blockId);
      if (!para || para !== word.para) return null;
      const style = styleOfCharAt(para.runs, word.start);
      const { blockId } = word;
      const end = { blockId, offset: word.start + text.length };
      return {
        ops: [
          { type: "deleteRange", blockId, start: word.start, end: word.end },
          { type: "insertText", at: { blockId, offset: word.start }, text, ...(style ? { style } : {}) },
        ],
        selectionAfter: { anchor: end, focus: end },
        origin: "command",
      };
    };

  /** Shows what can be done about a wrong word, and again once there are suggestions. */
  const offerCorrections = (word: Word & { blockId: string }, para: Paragraph, show: (entries: MenuEntry[]) => void, done: () => void = () => {}): void => {
    const then = (act: () => void) => (): void => {
      act();
      done();
    };
    const wrongWord = (suggestions: MenuEntry[]): MenuEntry[] => [
      ...suggestions,
      { kind: "sep" },
      { kind: "item", label: say("menus.ignoreAll"), onClick: then(() => spelling.ignore(word)) },
      ...(spelling.options?.addWord ? [{ kind: "item", label: say("menus.addToDictionary"), onClick: then(() => void spelling.addWord(word)) } as const] : []),
      { kind: "sep" },
    ];
    const note = (label: string): MenuEntry => ({ kind: "item", label, disabled: true, onClick: () => {} });
    if (!spelling.options?.suggest) return show(wrongWord([]).slice(1));
    show(wrongWord([note(say("menus.lookingForSuggestions"))]));
    const shown = contextMenu;
    void spelling
      .suggest(word)
      .catch(() => [])
      .then((found) => {
        if (contextMenu !== shown || !shown?.isOpen()) return;
        const fix = (s: string): MenuEntry => ({ kind: "item", label: s, onClick: then(() => dispatch(correctWord({ ...word, para }, s))) });
        show(wrongWord(found.length > 0 ? found.slice(0, 6).map(fix) : [note(say("menus.noSuggestions"))]));
      });
  };

  let lookingForMistake = false;
  /** Goes from one wrong word to the next, as each is dealt with. */
  const nextMistake = async (goingOn = false): Promise<void> => {
    if (mode === "view" || !spelling.options || lookingForMistake) return;
    lookingForMistake = true;
    const paras = paragraphsOf(doc).filter((p) => isPlaced(p.id));
    const from = orderedSelectionRange()?.end ?? { blockId: paras[0]?.id ?? "", offset: 0 };
    // At the caret, the word it is in counts too.
    const start = selection && isCollapsed(selection) ? { ...from, offset: spelling.at(from.blockId, from.offset)?.start ?? from.offset } : from;
    const editable = (blockId: string, w: Word): boolean => {
      const para = blockById(doc, blockId);
      return para !== undefined && isPlaced(blockId) && !isLocked(para, w);
    };
    const word = await spelling
      .next(paras.map((p) => p.id), start, editable)
      .catch(() => "failed" as const)
      .finally(() => (lookingForMistake = false));
    if (word === undefined || (mode as EditMode) === "view") return;
    if (word === "failed") return options.onNotice?.(say("menus.spellingFailed"));
    if (!word) return options.onNotice?.(goingOn ? say("menus.noMoreSpellingMistakes") : say("menus.noSpellingMistakesFound"), "info");
    const { blockId } = word;
    const para = blockById(doc, blockId)!;
    goTo({ blockId, offset: word.start }, { blockId, offset: word.end }, "center");
    refreshSelectionVisuals();
    proxy.focus();
    const place = selectionAnchorRect();
    if (!place) return;
    const goOn = (): void => void nextMistake(true);
    offerCorrections(
      word,
      para,
      (entries) => {
        contextMenu?.close();
        contextMenu = showContextMenu(place.left, place.top + place.height + 4, [...entries, { kind: "item", label: say("menus.nextMistake"), onClick: goOn }], { focus: true });
      },
      goOn,
    );
  };

  // The menu key and Shift+F10 make a contextmenu event that says nothing of where it came from.
  let menuByKey = false;
  const onMenuKey = (ev: KeyboardEvent): void => void (menuByKey = ev.key === "ContextMenu" || (ev.key === "F10" && ev.shiftKey));
  const onMenuPointer = (): void => void (menuByKey = false);
  container.addEventListener("keydown", onMenuKey, true);
  container.addEventListener("pointerdown", onMenuPointer, true);

  /** The menu for what is selected, with corrections for a wrong word. `finger`: what a finger is offered besides, and what of that had no room. `offered` is null where the host wants no more than that. */
  const openMenu = (clientX: number, clientY: number, pt: { pageIndex: number; x: number; y: number }, byKey: boolean, finger?: { offered: string[] | null; rest: TouchMenuItem[] }): void => {
    const rest: MenuEntry[] = finger ? finger.rest.map(({ label, run }) => ({ kind: "item", label, onClick: () => run([]) })) : [];
    const entries = finger ? (finger.offered ? [...rest, { kind: "sep" } as const, ...moreEntries(pt, finger.offered)] : rest) : buildContextEntries(pt, byKey);
    const show = (spellingEntries: MenuEntry[]): void => {
      const focus = contextMenu?.isOpen() ? contextMenu.hasFocus() : byKey;
      contextMenu?.close();
      const all = features.menu([...spellingEntries, ...entries]);
      if (all.length > 0) contextMenu = showContextMenu(clientX, clientY, all, { focus, isTouch: !!finger, over: finger && container, onClose: () => finger && options.onTouchMenu?.() });
    };
    const caret = selection && !(finger && cellSelection) && (finger || isCollapsed(selection)) && !selectedObject && mode !== "view" ? selection.focus : null;
    const word = caret && spelling.at(caret.blockId, caret.offset);
    const para = caret && blockById(doc, caret.blockId);
    const isOther = word && selection && !isCollapsed(selection) && selectedText() !== textOfRuns(para!.runs).slice(word.start, word.end);
    if (finger?.offered === null || !caret || !word || !para || isOther || isLocked(para, word)) return show([]);
    offerCorrections({ ...word, blockId: caret.blockId }, para, show);
  };

  const onContextMenu = (ev: MouseEvent): void => {
    if (inField(ev)) return; // the browser's own, to paste or correct
    if (touch?.isByFinger() && !menuByKey) return ev.preventDefault(); // Android's, for a finger that is held
    const byKey = menuByKey;
    menuByKey = false;
    const place = byKey && !selectedObject ? selectionAnchorRect() : null;
    const [clientX, clientY] = place ? [place.left, place.top + place.height] : [ev.clientX, ev.clientY];
    const pt = place ? paint.clientToPage(place.left, place.top + place.height / 2) : paint.clientToPage(clientX, clientY);
    if (!pt) return;
    ev.preventDefault();
    closeContextMenu();
    proxy.focus();

    // Word: right-click places focus unless it lands inside an existing range —
    // including a rectangular cell selection, which must survive so Merge /
    // Borders act on the whole dragged block, not just the clicked cell.
    if (!byKey && !pointInCellSelection(pt)) {
      // Off-page right-clicks are clamped onto the edge — don't let them "hit" a
      // background image there (mirrors the left-click rule).
      const imageId = pt.inside ? hitTestSelectableObject(objects(), pt.pageIndex, pt.x, pt.y, scope())?.blockId ?? null : null;
      const at = readonly && imageId ? hitTest(tree, pt.pageIndex, pt.x, pt.y, scope()) : null;
      if (at && positionWithinSelection(at)) {
        // The picture can't be selected instead here, only copied with what is selected around it.
      } else if (imageId) {
        // Preserve an F5 multi-select when the right-click lands on one of its
        // members, so "Group" stays reachable from the menu; otherwise select it.
        if (!(coSelected.length && allSelectedObjectIds().includes(imageId))) selectObject(imageId);
        caretIntoImageCell(imageId); // lets the Table section act on the image's cell
      } else {
        selectObject(null);
        const pos = hitTest(tree, pt.pageIndex, pt.x, pt.y, scope());
        if (pos && !positionWithinSelection(pos)) setSelection({ anchor: pos, focus: pos });
      }
      refreshSelectionVisuals();
    }

    openMenu(clientX, clientY, pt, byKey);
  };
  container.addEventListener("contextmenu", onContextMenu);

  // ---- selecting with a finger ---------------------------------------------

  /** The text of what is selected, if that is within one paragraph. */
  const selectedText = (): string | null => {
    const range = cellSelection ? null : orderedSelection();
    const para = range && range[0].blockId === range[1].blockId ? blockById(doc, range[0].blockId) : null;
    return range && para ? textOfRuns(para.runs).slice(range[0].offset, range[1].offset) : null;
  };

  /** What a right click offers, besides what a finger is offered already. */
  const moreEntries = (pt: { pageIndex: number; x: number; y: number }, shown: string[]): MenuEntry[] =>
    features.menu(buildContextEntries(pt, false, true).filter((e) => e.kind !== "item" || (!e.disabled && !shown.includes(e.label.toLowerCase()))));

  const wordRange = (pos: DocPosition): DocSelection | null => {
    const para = blockById(doc, pos.blockId);
    const word = para && wordAt(textOfRuns(para.runs), pos.offset);
    return word ? { anchor: { blockId: pos.blockId, offset: word.start }, focus: { blockId: pos.blockId, offset: word.end } } : null;
  };

  /** A finger was held at a point of the window. */
  const holdAt = (clientX: number, clientY: number): { on: TouchHeld; isNewWord?: boolean } | null => {
    endWord();
    closeContextMenu(); // it was for another place
    void loadOwnClip(); // copying has to be done within the tap
    const pt = paint.clientToPage(clientX, clientY);
    if (!pt) return null;
    const box = activeShapeText && objectRect(tree, activeShapeText);
    if (box && !(pt.pageIndex === box.pageIndex && pt.x >= box.x && pt.x < box.x + box.width && pt.y >= box.y && pt.y < box.y + box.height)) exitShapeText(false);
    if (pointInCellSelection(pt)) return { on: "text" };
    const id = pt.inside ? hitTestSelectableObject(objects(), pt.pageIndex, pt.x, pt.y, scope())?.blockId : undefined;
    const band = activeShapeText ? null : bandAtPoint(pt, true);
    if (band !== (activeStory?.band ?? null) && !(id && !activeStory)) {
      // The other part of the page takes a double tap; until then there is only its menu.
      if (mode === "view" || !pt.inside) return null;
      const way: MenuEntry = band
        ? { kind: "item", label: bandLabel(band, pt.pageIndex), onClick: () => editBand(band, pt.pageIndex) }
        : { kind: "item", label: say("menus.closeHeaderFooter"), onClick: () => setStory(null) };
      contextMenu = showContextMenu(clientX, clientY, [way], { focus: false, isTouch: true, over: container });
      return null;
    }
    if (activeStory && activeStory.pageIndex !== pt.pageIndex) setStory({ ...activeStory, pageIndex: pt.pageIndex });
    const pos = hitTest(tree, pt.pageIndex, pt.x, pt.y, scope());
    if (pos && !selectedObject && positionWithinSelection(pos)) return { on: "text" };
    if (id) {
      selectObject(id);
      if (selectedObject) return (refreshSelectionVisuals(), { on: "object" });
    }
    selectObject(null);
    if (!pos) return null;
    const eq = pt.inside ? inlineEquationAt(tree, pt.pageIndex, pt.x, pt.y, scope()) : null;
    if (eq) {
      setSelection({ anchor: { blockId: eq.blockId, offset: eq.start }, focus: { blockId: eq.blockId, offset: eq.end } });
      return { on: "text" };
    }
    const word = wordRange(pos);
    const near = 10 / paint.getZoom();
    const isOn = word && selectionRects(tree, word, scope()).some((r) => r.pageIndex === pt.pageIndex && pt.x > r.x - near && pt.x < r.x + r.width + near && pt.y > r.y - near && pt.y < r.y + r.height + near);
    setSelection(isOn ? word : { anchor: pos, focus: pos });
    return isOn ? { on: "text", isNewWord: true } : { on: "caret" };
  };

  /** The first and the last line of what is selected, in the window. */
  const selectionEnds = (): { start: Place; end: Place } | null => {
    const placed = (r: Rect): Place | null => {
      const at = pageRectToClient(r.pageIndex, r.x, r.y, r.width, r.height);
      return at && { left: at.left, top: at.top, right: at.left + at.width, bottom: at.top + at.height };
    };
    if (selectedObject) {
      const r = objectRect(objects(), selectedObject);
      const at = r && placed(r);
      return at && { start: at, end: at };
    }
    if (cellSelection) {
      const rects = cellSelectionRects();
      const around = (page: number): Place | null => {
        const all = rects.filter((r) => r.pageIndex === page).flatMap((r) => placed(r) ?? []);
        return all.length ? { left: Math.min(...all.map((r) => r.left)), top: Math.min(...all.map((r) => r.top)), right: Math.max(...all.map((r) => r.right)), bottom: Math.max(...all.map((r) => r.bottom)) } : null;
      };
      const pages = rects.map((r) => r.pageIndex);
      const [first, last] = [around(Math.min(...pages)), around(Math.max(...pages))];
      return first && last && { start: { ...first, bottom: first.top }, end: { ...last, top: last.bottom } };
    }
    if (!selection) return null;
    const range = orderedSelection();
    if (!range) {
      const c = caretRect(tree, selection.focus, scope());
      const at = c && placed({ ...c, width: 0 });
      return at && { start: at, end: at };
    }
    const rects = selectionRects(tree, selection, scope());
    const [first, last] = [rects[0], rects.at(-1)];
    const [a, b] = [first && placed(first), last && placed(last)];
    if (!first || !last || !a || !b) return null;
    // The place itself, as a line from right to left begins on the right. But the end of a line
    // is also the beginning of the next.
    const xOf = (pos: DocPosition, line: Rect): number | null => {
      const c = caretRect(tree, pos, scope());
      return c && !c.angle && c.pageIndex === line.pageIndex && Math.abs(c.y - line.y) < 1 ? placed({ ...c, width: 0 })?.left ?? null : null;
    };
    return { start: { ...a, left: xOf(range[0], first) ?? a.left }, end: { ...b, right: xOf(range[1], last) ?? b.right } };
  };

  const placeIn = (p: Place) => paint.clientToPage((p.left + p.right) / 2, (p.top + p.bottom) / 2);

  const touchItems = (held: TouchHeld): TouchMenuItem[] => {
    const chosen = options.touch?.menu;
    if (chosen === null) return [];
    const isCaret = held === "caret";
    const ends = selectionEnds();
    const at = ends && placeIn(ends.start);
    const isEditable = mode !== "view" && !sdtBlocksEdit();
    const word = isCaret && selection ? wordRange(selection.focus) : null;
    const all: Record<Exclude<TouchMenuBuiltin, "more">, { label: string; icon?: string; isOffered: boolean; run: () => void }> = {
      cut: { label: say("common.cut"), isOffered: isEditable && !isCaret, run: () => void copyByFinger(true) },
      copy: { label: say("common.copy"), isOffered: !isCaret, run: () => void copyByFinger() },
      paste: { label: say("common.paste"), isOffered: isEditable, run: () => void pasteFromClipboard(false, true) },
      comment: { label: say("menus.comment"), isOffered: held === "text" && !cellSelection && (mode !== "view" || !!options.commentOnly), run: startComment },
      select: { label: say("menus.select"), isOffered: !!word, run: () => word && (setSelection(word), touch?.offer("text")) },
      selectAll: {
        label: say("menus.selectAll"),
        isOffered: isCaret,
        run: () => {
          const edges = documentEdges(tree, scope());
          if (edges) setSelection({ anchor: edges.start, focus: edges.end, all: true });
          touch?.offer("text");
        },
      },
      find: { label: say("common.find"), isOffered: !!options.onFind && (!!chosen || mode === "view"), run: () => options.onFind?.(selectedText()) },
    };
    const more = moreItem();
    const isMoreWanted = !chosen || chosen.includes("more");
    const offered: string[] = [];
    const given = (chosen ?? [...DEFAULT_TOUCH_MENU, ...((held === "text" || (isCaret && options.touch?.isFormattingAtCaret)) && mode !== "view" ? options.touch?.formatting ?? [] : []), "more" as const]).flatMap((id): (TouchMenuItem | "more")[] => {
      if (typeof id !== "string" || id === "more") return [id];
      const { isOffered, ...item } = all[id] ?? {};
      if (!isOffered) return [];
      offered.push(id);
      return [{ id, ...item } as TouchMenuItem];
    });
    touchOffered = isMoreWanted ? offered : null;
    return given.flatMap((i) => (i !== "more" ? [i] : !isCaret && at && moreEntries(at, offered).length > 0 ? [more] : []));
  };
  let touchOffered: string[] | null = [];
  const DEFAULT_TOUCH_MENU: readonly TouchMenuBuiltin[] = ["cut", "copy", "paste", "comment", "select", "selectAll", "find"];

  /** What a right click offers, after what the menu had no room for. */
  const moreItem = (): TouchMenuItem => ({
    id: "more",
    isMore: true,
    label: say("common.more"),
    icon: '<svg viewBox="0 0 20 20" fill="currentColor" aria-hidden="true"><circle cx="4" cy="10" r="1.8"/><circle cx="10" cy="10" r="1.8"/><circle cx="16" cy="10" r="1.8"/></svg>',
    run: (rest) => {
      const ends = selectionEnds();
      const at = ends && placeIn(ends.start);
      if (at) openMenu(ends.start.left, ends.start.bottom + 8, at, false, { offered: touchOffered, rest });
    },
  });

  // Only where fingers are the main way to point: with a mouse nothing changes, also on a laptop
  // with a touch screen.
  const fingers = options.touch?.selection === false ? null : matchMedia("(pointer: coarse)");
  const onPointerKind = (): void => {
    if (!fingers?.matches) {
      touch?.destroy();
      touch = null;
      proxy.el.style.pointerEvents = "";
    } else if (!touch) {
      void import("./input/touchSelection").then(({ createTouchSelection }) => {
        if (destroyed || touch || !fingers.matches) return;
        proxy.el.style.pointerEvents = "none"; // or a finger on the caret gets the browser's own menu as well
        touch = createTouchSelection({
          container,
          getSelection: () => selection,
          setSelection,
          getCells: () => cellSelection,
          setCells: setCellSelection,
          hasObject: () => !!selectedObject,
          hold: holdAt,
          positionAt: (x, y) => {
            const pt = paint.clientToPage(x, y);
            return pt && hitTest(tree, pt.pageIndex, pt.x, pt.y, scope());
          },
          wordAt: wordRange,
          compare: (a, b) => comparePositions(tree, a, b, scope()),
          cellAt: (x, y) => {
            const pt = scope() ? null : paint.clientToPage(x, y);
            return pt && hitTestCell(tree, pt.pageIndex, pt.x, pt.y);
          },
          cellOf: (pos) => {
            const at = scope() ? null : caretRect(tree, pos);
            return at && hitTestCell(tree, at.pageIndex, at.x, at.y + at.height / 2);
          },
          ends: selectionEnds,
          items: touchItems,
          more: moreItem,
          settle: endWord,
          focus: () => proxy.focusForKey(),
          taps: () => taps,
          onMenu: () => options.onTouchMenu?.(),
        });
      }, () => {});
    }
  };
  onPointerKind();
  fingers?.addEventListener("change", onPointerKind);

  // Esc while cropping commits the crop and stays on the image (keeps it selected),
  // rather than falling through to the object-deselect Escape in selectionController.
  // Capture phase so it pre-empts that bubble-phase handler on the same container.
  const onCropKeyCapture = (ev: KeyboardEvent): void => {
    if (ev.key === "Escape" && objectFrame.isCropping()) {
      exitCropMode(true);
      ev.preventDefault();
      ev.stopPropagation();
    }
  };
  container.addEventListener("keydown", onCropKeyCapture, true);

  /** Open a header or footer with the caret at its start, to type right away. */
  const editBand = (band: "header" | "footer", pageIndex: number): void => {
    setStory({ band, pageIndex }); // also hides the hover affordance (see setStory)
    if (!activeStory) return proxy.focus();
    // hitTest in the now-active story scope, at the band's top-left, resolves
    // to the first line's start offset.
    const pg = tree.pages[pageIndex];
    if (pg) {
      const rect = bandRegionRect(pg, band);
      const pos = hitTest(tree, pageIndex, rect.x + 1, rect.y + 1, scope());
      if (pos) setSelection({ anchor: pos, focus: pos });
      followCaret();
    }
    proxy.focus();
  };

  const openHeaderFooter = (band: "header" | "footer"): void => {
    if (mode === "view") return;
    const at = selectedObject ? objectRect(objects(), selectedObject) : selection && caretRect(tree, selection.focus, scope());
    editBand(band, at?.pageIndex ?? activeStory?.pageIndex ?? 0);
  };

  // Header/footer hover affordance: pointing at a header/footer margin band
  // outlines the band area and offers an "Edit" button (a discoverable path into
  // band-edit mode alongside the preserved double-click). Pure DOM overlay.
  const bandHover = createBandHoverController({
    getPageElement: (i) => paint.getPageElement(i),
    getZoom: () => paint.getZoom(),
    onEdit: editBand,
  });
  const updateBandHover = (clientX: number, clientY: number, buttons: number): void => {
    // Idle pointer only, and never while a band is already open (the story-edit
    // dimming/boundary is the affordance then) or an object is selected. Also
    // never in view mode: it's read-only (editing entry points are misleading and
    // would surface raw field tokens), gated on the LIVE mode. "suggest" mode
    // still edits (via the review interceptor), so it keeps the affordance.
    if (buttons !== 0 || activeStory || selectedObject || mode === "view") {
      bandHover.hide();
      return;
    }
    const pt = paint.clientToPage(clientX, clientY);
    if (!pt || !pt.inside) {
      bandHover.hide();
      return;
    }
    const band = bandAtPoint(pt);
    const pg = band ? tree.pages[pt.pageIndex] : undefined;
    if (!band || !pg) {
      bandHover.hide();
      return;
    }
    bandHover.show(band, pt.pageIndex, bandRegionRect(pg, band));
  };

  // Hover highlighting for content controls (incl. nested) — point at any control
  // to see its frame(s) and breadcrumb, without moving the caret. Coalesced to at
  // most one probe pass per animation frame (mousemove can outpace the frame
  // rate), on the latest pointer position — mirrors the selection controller's
  // hover throttle.
  let sdtHoverRaf: number | null = null;
  let sdtHoverEvent: MouseEvent | null = null;
  const onSdtHoverMove = (ev: MouseEvent): void => {
    sdtHoverEvent = ev;
    if (sdtHoverRaf !== null) return;
    sdtHoverRaf = requestAnimationFrame(() => {
      sdtHoverRaf = null;
      const e = sdtHoverEvent;
      if (!e) return;
      updateHoverAdornment(e.clientX, e.clientY, e.buttons);
      updateInspectorHover(e.clientX, e.clientY, e.buttons);
      updateBandHover(e.clientX, e.clientY, e.buttons);
    });
  };
  const onSdtHoverLeave = (): void => {
    sdtHoverEvent = null; // a queued rAF must not re-apply hover after leave
    bandHover.hide();
    if (inspectorActive && lastInspectorHover !== null) {
      lastInspectorHover = null;
      options.onInspectorHover?.(null);
    }
    // Mirror the hover clear for the probe: leaving the container skips the
    // off-page path in updateInspectorHover, so clear it here to avoid a stale read.
    if (probeActive && lastProbeKey !== "") {
      lastProbeKey = "";
      options.onInspectorProbe?.(null);
    }
    if (hoverSdtChain.length === 0) return;
    hoverSdtChain = [];
    lastHoverKey = "";
    renderSdtAdornment();
  };
  container.addEventListener("mousemove", onSdtHoverMove);
  container.addEventListener("mouseleave", onSdtHoverLeave);

  /** A point of a page: the page, and how far along it is. */
  interface Held { page: HTMLElement; x: number; y: number }
  const holdPoint = (clientX: number, clientY: number): Held | null => {
    const at = paint.clientToPage(clientX, clientY);
    const page = at && paint.getPageElement(at.pageIndex);
    if (!page) return null;
    const r = page.getBoundingClientRect();
    return { page, x: (clientX - r.left) / r.width, y: (clientY - r.top) / r.height };
  };

  /** Zooms, and scrolls so that `held` is at (x, y) again. Without it the middle of the view
   *  stays. `isMoving`: one of many steps (see PaintScheduler.setZoom). */
  let isHosts = false; // The editor grows with its document, so the host is what scrolls.
  const applyZoom = (next: number, held?: Held | null, x = 0, y = 0, isMoving = false): void => {
    const before = paint.getZoom();
    const byHand = !!held;
    // Somebody else can have deleted what was on that page, and the page with it.
    if (held && !held.page.isConnected) held = holdPoint(x, y);
    if (!held && !byHand) {
      const rect = container.getBoundingClientRect();
      [x, y] = [rect.left + container.clientLeft + container.clientWidth / 2, rect.top + rect.height / 2];
      held = holdPoint(x, y);
    }
    const height = container.offsetHeight; // not clientHeight, which a scrollbar changes
    paint.setZoom(next, isMoving);
    const after = paint.getZoom();
    if (after === before && !byHand) return;
    if (after !== before) {
      refreshObjectFrame(); // the selection frame's geometry is zoom-scaled
      refreshMultiSelectOverlay(); // co-selected outlines are zoom-scaled too
      touch?.update();
      // The hidden field stays at the caret: left behind, it makes the editor higher than its document.
      const caret = selection && caretRect(tree, selection.focus, scope());
      const at = caret && paint.caretToContainer(caret);
      if (at) proxy.moveTo(at.left, at.top, caret.height);
      bandHover.hide(); // the affordance is zoom-scaled too; it re-shows on the next hover
    }
    if (held) {
      const r = held.page.getBoundingClientRect();
      const [dx, dy] = [r.left + held.x * r.width - x, r.top + held.y * r.height - y];
      if (after !== before) isHosts = container.offsetHeight !== height;
      container.scrollBy({ left: dx, top: isHosts ? 0 : dy, behavior: "instant" });
      // What is the host's only moves when somebody zooms at a point of the page.
      if (isHosts && byHand) scrollAlong(container, dy);
    }
    if (after !== before) options.onZoomChange?.(after);
  };

  // Ctrl/Cmd + wheel zooms (Word/browser convention), anchored on the cursor so
  // the point under the pointer stays put across the zoom. Two fingers on a trackpad
  // arrive as the same event, many small ones instead of one for each notch.
  let wheelAt: { held: Held | null; x: number; y: number; time: number } | null = null;
  const onWheel = (ev: WheelEvent): void => {
    if (!ev.ctrlKey && !ev.metaKey) return;
    ev.preventDefault();
    if (!ev.deltaY) return;
    const isNotch = ev.deltaMode !== 0 || Math.abs(ev.deltaY) >= 50;
    const by = isNotch ? (ev.deltaY < 0 ? zoomStep : 1 / zoomStep) : Math.exp(-ev.deltaY / 100);
    // The same point for all of one movement: Safari scrolls by whole points only, and what is lost to that would add up.
    if (wheelAt?.x !== ev.clientX || wheelAt.y !== ev.clientY || ev.timeStamp - wheelAt.time > 300) wheelAt = { held: holdPoint(ev.clientX, ev.clientY), x: ev.clientX, y: ev.clientY, time: 0 };
    wheelAt.time = ev.timeStamp;
    applyZoom(paint.getZoom() * by, wheelAt.held, ev.clientX, ev.clientY, true);
  };
  container.addEventListener("wheel", onWheel, { passive: false });

  // A phone's keyboard only covers the page: the window stays as large, and what is seen of it
  // gets smaller. If the caret was in view, it stays so, and the end of the document has room to
  // come out from under it.
  const vv = window.visualViewport;
  let seen = seenOfWindow();
  /** What is seen of the text. */
  const seenOfText = (): ReturnType<typeof seenOf> => {
    const [area, room] = [seenOf(container), options.room?.()];
    return room ? { ...area, top: Math.max(area.top, room.top), bottom: Math.min(area.bottom, room.bottom) } : area;
  };
  const caretSeen = (area: ReturnType<typeof seenOf>): boolean => {
    const caret = selection && caretRect(tree, selection.focus, scope());
    const at = caret && paint.caretInWindow(caret);
    return !!at && proxy.hasFocus() && at.top >= area.top && at.bottom <= area.bottom && at.left >= area.left && at.right <= area.right;
  };
  const keepCaretSeen = (change: () => void): void => {
    const was = caretSeen(seenOfText());
    change();
    const caret = selection && caretRect(tree, selection.focus, scope());
    if (was && caret && !caretSeen(seenOfText())) paint.ensureVisible(caret, "nearest", options.room);
  };
  const zoomInPlace = (next: number): void => {
    const area = seenOfText();
    const caret = selection && caretRect(tree, selection.focus, scope());
    const at = caret && caretSeen(area) ? paint.caretInWindow(caret) : null;
    const [x, y] = at ? [at.left, (at.top + at.bottom) / 2] : [(area.left + area.right) / 2, (area.top + area.bottom) / 2];
    keepCaretSeen(() => applyZoom(next, holdPoint(x, y), x, y));
  };
  /** Whether what is written in stays in view when the page is moved: from when the keyboard comes until somebody scrolls. */
  let follows = false;
  /** How much of the text the keyboard covers, and what a box in the pages needs under the last one. */
  let covered = 0;
  const padFor = (more = 0): void => void (container.style.paddingBottom = covered + more > 1 ? `${Math.round(covered + more)}px` : "");
  /** Brings a box of ours that is in the pages all into view, between the bars and the keyboard. With a mouse the browser does. */
  const showBox = (box: HTMLElement): void => {
    if (!isFingerFirst()) return;
    follows = true;
    const at = (): DOMRect => box.getBoundingClientRect();
    padFor();
    if (box.matches(".cw-sdt-list")) {
      const { top, bottom } = { ...seenOfWindow(), ...options.room?.() };
      box.style.maxHeight = `${Math.max(60, Math.min(240, bottom - top - 24))}px`;
    }
    // In a long page the bars make room as it scrolls, which moves the text once more.
    for (let times = 0; times < 4; times++) {
      bringIntoView(container, at, "nearest", options.room);
      const area = seenOfText(); // the bars first, as they move the text
      const now = at();
      if (now.top >= area.top - 1 && now.bottom <= area.bottom + 1) return;
      // At the end of the document it is over what can be scrolled to.
      if (times > 0 && now.bottom > area.bottom) padFor(now.bottom - area.bottom + 8);
    }
  };
  /** The box of ours that is being written in or chosen from, if it is in the pages. */
  const openBox = (): HTMLElement | null => {
    const list = container.querySelector<HTMLElement>(".cw-sdt-list");
    if (list) return list;
    const field = (container.getRootNode() as Node & DocumentOrShadowRoot).activeElement;
    return field && field !== proxy.el && container.contains(field) && field.matches("input, textarea, select") ? (field.closest<HTMLElement>(".cw-comment-bubble, .cw-sdt-list") ?? (field as HTMLElement)) : null;
  };
  /** Where what is fixed began. An iPhone moves the page a moment after the keyboard has come. */
  let zero = zeroOfFixed();
  const onViewportResize = (ev?: Event): void => {
    const [was, wasZero] = [seen, zero];
    [seen, zero] = [seenOfWindow(), zeroOfFixed()];
    options.onKeyboard?.();
    covered = vv!.scale < 1.01 ? Math.max(0, Math.min(container.getBoundingClientRect().bottom, endOfFixed()) - seen.bottom) : 0;
    padFor();
    const caret = selection && caretRect(tree, selection.focus, scope());
    const at = caret && paint.caretInWindow(caret);
    const moved = zero - wasZero;
    const box = openBox();
    if (ev?.type === "resize") {
      const r = box?.getBoundingClientRect();
      if (r) follows ||= r.bottom - moved > was.top && r.top - moved < was.bottom;
      else follows = !!at && seen.bottom - seen.top < was.bottom - was.top && at.top - moved >= was.top && at.bottom - moved <= was.bottom;
    }
    if (!follows) return;
    if (!box && caret && proxy.hasFocus()) paint.ensureVisible(caret, "nearest", options.room);
    if (box && vv!.scale < 1.01) showBox(box);
  };
  /** The page was moved for a field. Scrolling changes nothing of where what is seen begins. */
  const onViewportMove = (): void => {
    if (vv!.scale > 1.01) return;
    const now = seenOfWindow();
    if (Math.abs(now.top - seen.top) >= 1 || Math.abs(now.bottom - seen.bottom) >= 1 || Math.abs(zeroOfFixed() - zero) >= 1) onViewportResize();
  };
  vv?.addEventListener("resize", onViewportResize);
  vv?.addEventListener("scroll", onViewportMove);
  const onByHand = (): void => void (follows = false);
  /** The page may be moved for a field that somebody taps. */
  const onField = (ev: Event): void => {
    if (ev.target === proxy.el || follows) return;
    follows = true;
    // Typing goes on in a comment that was scrolled away.
    const box = ev.type === "input" && openBox();
    if (box && (vv?.scale ?? 1) < 1.01) showBox(box);
  };
  if (vv) window.addEventListener("scroll", onViewportMove, { passive: true });
  if (vv) for (const by of ["touchstart", "wheel"]) window.addEventListener(by, onByHand, { capture: true, passive: true });
  for (const type of ["focusin", "input"]) container.addEventListener(type, onField);

  // Two fingers zoom the document (touch), not the page around it, and move it along. What was
  // between them when they came down stays between them. With touch events, as only those can keep
  // the browser from scrolling by itself, after which it would tell us no more of the fingers.
  let pinch: { held: Held | null; dist: number; zoom: number; x: number; y: number; by: number; targets: EventTarget[] } | null = null;
  let pinchRaf: number | null = null;
  const fingersOf = (ev: TouchEvent): Touch[] => [...ev.touches].filter((t) => container.contains(t.target as Node) || pinch?.targets.includes(t.target));
  const spread = ([a, b]: Touch[]): { dist: number; x: number; y: number } => ({
    dist: Math.max(1, Math.hypot(a!.clientX - b!.clientX, a!.clientY - b!.clientY)),
    x: (a!.clientX + b!.clientX) / 2,
    y: (a!.clientY + b!.clientY) / 2,
  });
  const applyPinch = (): void => {
    pinchRaf = null;
    if (pinch) applyZoom(pinch.zoom * pinch.by, pinch.held, pinch.x, pinch.y, true);
  };
  const endPinch = (): void => {
    if (pinchRaf !== null) {
      cancelAnimationFrame(pinchRaf);
      applyPinch(); // the last of it
    }
    for (const t of pinch?.targets ?? []) {
      t.removeEventListener("touchmove", onPinchMove as EventListener);
      for (const type of ["touchend", "touchcancel"]) t.removeEventListener(type, onPinchEnd as EventListener);
    }
    pinch = null;
  };
  const onPinchStart = (ev: TouchEvent): void => {
    const fingers = fingersOf(ev);
    endPinch();
    if (fingers.length !== 2) return;
    if (ev.cancelable) ev.preventDefault();
    const at = spread(fingers);
    pinch = { ...at, held: holdPoint(at.x, at.y), zoom: paint.getZoom(), by: 1, targets: fingers.map((t) => t.target) };
    // A finger stays with what it came down on, even when that is taken out: a page that is no longer seen.
    for (const t of pinch.targets) {
      t.addEventListener("touchmove", onPinchMove as EventListener, { passive: false });
      for (const type of ["touchend", "touchcancel"]) t.addEventListener(type, onPinchEnd as EventListener);
    }
  };
  const onPinchMove = (ev: TouchEvent): void => {
    const fingers = pinch && fingersOf(ev);
    if (!pinch || fingers?.length !== 2) return;
    if (ev.cancelable) ev.preventDefault();
    const { dist, x, y } = spread(fingers);
    Object.assign(pinch, { by: dist / pinch.dist, x, y });
    pinchRaf ??= requestAnimationFrame(applyPinch);
  };
  const onPinchEnd = (ev: TouchEvent): void => {
    if (pinch && fingersOf(ev).length !== 2) endPinch();
  };
  container.addEventListener("touchstart", onPinchStart, { passive: false });
  container.addEventListener("touchmove", onPinchMove, { passive: false });
  container.addEventListener("touchend", onPinchEnd);
  container.addEventListener("touchcancel", onPinchEnd);

  // Two fingers on a trackpad in Safari, which has events of its own for them. An iPhone sends them too, beside those above.
  interface GestureEvent extends UIEvent { scale: number; clientX: number; clientY: number }
  let gesture: { held: Held | null; zoom: number } | null = null;
  const onGesture = (e: Event): void => {
    const ev = e as GestureEvent;
    if (ev.cancelable) ev.preventDefault();
    if (pinch) return void (gesture = null);
    if (ev.type === "gesturestart") gesture = { held: holdPoint(ev.clientX, ev.clientY), zoom: paint.getZoom() };
    else if (gesture) applyZoom(gesture.zoom * ev.scale, gesture.held, ev.clientX, ev.clientY, true);
    if (ev.type === "gestureend") gesture = null;
  };
  const GESTURES = ["gesturestart", "gesturechange", "gestureend"];
  for (const type of GESTURES) container.addEventListener(type, onGesture, { passive: false });

  // Live style context for child documents — read off the CURRENT doc each call
  // so children reflect edits (e.g. a redefined style) the moment they re-render.
  const getStyleContext = (): StyleContext => {
    const ctx: StyleContext = { section: doc.section };
    if (doc.stylesheet) ctx.stylesheet = doc.stylesheet;
    if (doc.lists) ctx.lists = doc.lists;
    if (doc.sdts) ctx.sdts = doc.sdts;
    if (doc.fields) ctx.fields = doc.fields;
    ctx.defaultStyleId = doc.stylesheet?.defaultStyleId;
    // Proxy over this document's media/relationships: the session store is shared,
    // so a child resolves the parent's images and registers new ones back into it.
    ctx.media = { resolve: (id) => mediaUrl(id), register: (bytes, mime) => registerMediaBytes(bytes, mime) };
    return ctx;
  };

  return {
    focus(): void {
      proxy.focus();
    },
    getDocument(): Document {
      return bare ?? doc;
    },
    getSelectedRanges: selectedRanges,
    getSelection(): DocSelection | null {
      return selection;
    },
    setSelection(sel: DocSelection | null): void {
      setSelection(sel);
    },
    getLayoutTree(): LayoutTree {
      return tree;
    },
    getDocumentPages: ownPages,
    getStyleContext,
    createChild: (): ChildDocument => {
      const child = createChildDocument({
        getStyleContext,
        makeEditor: makeChildEditor,
        ...(options.theme ? { theme: options.theme } : {}),
        ...(options.behavior ? { behavior: options.behavior } : {}),
      });
      children.add(child);
      return {
        ...child,
        destroy: () => {
          children.delete(child);
          child.destroy();
        },
      };
    },
    getSelectedObject(): string | null {
      return selectedObject;
    },
    getSelectedShape(): ShapeBlock | null {
      return selectedObject ? (locateShape(doc, selectedObject)?.block ?? null) : null;
    },
    getSelectedObjectProps() {
      if (!selectedObject) return null;
      const shp = locateShape(doc, selectedObject)?.block;
      if (shp) return { kind: "shape" as const, widthPx: shp.widthPx, heightPx: shp.heightPx, align: shp.align, wrap: shp.wrap ?? "block", rotation: shp.rotation ?? 0 };
      const img = locateImage(doc, selectedObject)?.image;
      if (img) return { kind: "image" as const, widthPx: img.widthPx, heightPx: img.heightPx, align: img.align, wrap: img.wrap ?? "block", rotation: img.rotation ?? 0 };
      return null;
    },
    groupShapes: groupSelectedShapes,
    ungroupShape: ungroupSelectedShape,
    canGroupShapes: canGroupSelection,
    canUngroupShape: selectedIsGroup,
    getChangeLog(): Change[] {
      return recorder.changes();
    },
    getChangeHead(): number {
      return recorder.head();
    },
    applyRemote,
    restored,
    setPeerPresence,
    removePeer,
    isReadonly: (): boolean => mode === "view",
    getMode: (): EditMode => mode,
    setMode,
    setDecorations: (specs: DecorationSpec[]): void => {
      decorationSpecs = specs;
      refreshDecorations();
    },
    invalidateDecorations: (): void => {
      refreshDecorations();
    },
    getReview: (): ReviewLayer => review,
    seedReview,
    // The effective roster: configured base + live editors (presence-merged).
    getKnownUsers: (): UserInfo[] => mentionableUsers(),
    setKnownUsers: (users: UserInfo[]): void => { knownUsers = users; },
    setSpellcheck: (opts) => spelling.setOptions(opts),
    nextMistake: () => void nextMistake(),
    acceptSuggestion: (id: string): void => commitResolution(() => acceptSuggestion(doc, review, id)),
    rejectSuggestion: (id: string): void => commitResolution(() => rejectSuggestion(doc, review, id)),
    acceptAllSuggestions: (): void => commitResolution(() => acceptAllSuggestions(doc, review)),
    rejectAllSuggestions: (): void => commitResolution(() => rejectAllSuggestions(doc, review)),
    addComment: (body, mentions) => addComment(body, mentions),
    startComment,
    replyToComment,
    resolveThread,
    applyRemoteReviewOp,
    dropReviewOp,
    openCommentDraft: comments.openDraft,
    takeCommentDraft: comments.takeDraft,
    dispatch,
    toggleStyle,
    setCharStyle,
    stepFontSize,
    currentFormat(): CurrentFormat {
      const focus = selection?.focus;
      const at = focus ?? (selectedObject || activeStory ? undefined : documentEdges(tree)?.start);
      const block = at ? blockById(doc, at.blockId) : undefined;
      const char = block && at ? typingStyleAt(block.runs, at.offset) : undefined;
      const effective = { ...(char ?? {}), ...(pendingStyle ?? {}) };
      const list = block?.style.list;
      let listKind: CurrentFormat["listKind"] = null;
      if (list) {
        const def = doc.lists?.[list.listId];
        const level = def?.levels[Math.min(list.level, def.levels.length - 1)];
        if (level) listKind = level.format === "bullet" ? "bullet" : "number";
      }
      return {
        styleId: block?.style.namedStyle ?? (block ? "Normal" : null),
        fontFamily: effective.fontFamily ?? null,
        fontSizePx: effective.fontSizePx ?? null,
        lineHeight: block?.style.lineHeight ?? null,
        bold: effective.bold === true,
        italic: effective.italic === true,
        underline: effective.underline === true,
        strikethrough: effective.strikethrough === true,
        highlight: effective.highlightColor !== undefined && effective.highlightColor !== null,
        superscript: effective.verticalAlign === "super",
        subscript: effective.verticalAlign === "sub",
        caps: effective.caps === true,
        smallCaps: effective.smallCaps === true,
        doubleStrikethrough: effective.doubleStrikethrough === true,
        underlineStyle: effective.underlineStyle ?? null,
        underlineColor: effective.underlineColor ?? null,
        positionPx: effective.positionPx ?? null,
        widthScalePct: effective.widthScalePct ?? null,
        letterSpacingPx: effective.letterSpacingPx ?? null,
        kerningMinPx: effective.kerningMinPx ?? null,
        emphasisMark: effective.emphasisMark ?? null,
        outline: effective.outline === true,
        shadow: effective.shadow === true,
        emboss: effective.emboss === true,
        imprint: effective.imprint === true,
        fitTextPx: effective.fitTextPx ?? null,
        align: block?.style.align ?? null,
        direction: block?.style.direction ?? null,
        listKind,
        imageSelected: selectedIsImage(),
        shapeSelected: selectedIsShape(),
        multipleShapesSelected: canGroupSelection(),
        groupSelected: selectedIsGroup(),
        inTable: !!cellSelection || (focus ? locateParagraph(doc, focus.blockId)?.kind === "cell" : false),
        // A selected image inside a control counts too (its caret is cleared), so
        // the Controls ribbon group lights up instead of leaving the user no clue.
        inContentControl: selectedObject
          ? objectSdtChain(selectedObject).length > 0
          : focus
            ? sdtAtPosition(doc, focus) !== null
            : false,
      };
    },
    currentParaStyle(): ParaStyle | null {
      const focus = selection?.focus;
      if (!focus) return null;
      const loc = locateParagraph(doc, focus.blockId);
      return loc ? paragraphAt(doc, loc).style : null;
    },
    align,
    inspectContentControl: inspectSdtAtCaret,
    activeContentControlId: activeSdtId,
    recalculateToc,
    /** Drop all cached layout and re-lay-out + repaint. Call after a FontFace the
     *  document depends on finishes loading post-mount (e.g. the lazily-loaded CJK
     *  fallback), so widths re-measure against the now-available face instead of the
     *  browser's interim system substitute. */
    refreshFonts(): void {
      forgetWidths();
      engine.reset();
      relayout();
      paint.repaint();
      // Re-measure every geometry-dependent overlay against the new layout (mirror
      // afterMutation's overlay pass), so review pins, search highlights, peer
      // carets, and the object frame don't keep stale positions until the next edit.
      // No model change occurred, so DON'T call notifyChange() (it fires onChange)
      // and DON'T chase the caret into view (the load mustn't scroll the viewport).
      refreshSelectionVisuals();
      refreshObjectFrame();
      if (searchQuery) {
        runSearch();
        paintSearch();
      }
      paintRemoteCarets();
      refreshReviewDecorations();
      refreshDecorations(); // embedder custom decorations re-measured too
      mirror.sync(state());
    },
    setZoom: (z: number): void => applyZoom(z),
    getZoom: () => paint.getZoom(),
    setShowGrid: (show: boolean): void => paint.setShowGrid(show),
    getShowGrid: () => paint.getShowGrid(),
    setDebugOverlay: (kind: string, on: boolean): void => paint.setDebugOverlay(kind, on),
    setSnapToGrid: (snap: boolean): void => paint.setSnapToGrid(snap),
    getSnapToGrid: () => paint.getSnapToGrid(),
    setGridSpacing: (px: number): void => paint.setGridSpacing(px),
    getGridSpacing: () => paint.getGridSpacing(),
    setShowFormattingMarks: (show: boolean): void => paint.setShowFormattingMarks(show),
    getShowFormattingMarks: () => paint.getShowFormattingMarks(),
    armFormatPainter,
    cancelFormatPainter,
    copy: (): void => {
      // extractFragment runs synchronously inside copySelection, so the
      // clipboard write captures the selection before any later edit.
      void copySelection();
    },
    cut: (): void => {
      if (!selectedObject && !cellSelection && (!selection || isCollapsed(selection))) return; // nothing is copied, so nothing goes
      if (sdtBlocksEdit()) return;
      void copySelection(true);
      deleteSelected();
    },
    setKeyboard: (isWanted) => proxy.setKeyboard(isWanted),
    keepCaretSeen,
    zoomInPlace,
    touchMenu: () => (hasTouchMenu() ? { isShown: touch!.isMenuShown() || !!contextMenu?.isOpen() } : null),
    paste: (): void => {
      void pasteFromClipboard();
    },
    revealBlock: (blockId: string): void => {
      if (!blockById(doc, blockId)) return;
      const start = { blockId, offset: 0 };
      if (!goTo(start, start, "center")) setSelection({ anchor: start, focus: start });
    },
    getBlockPage: (blockId: string): number | null => {
      const rect = caretRect(tree, { blockId, offset: 0 });
      return rect ? rect.pageIndex + 1 : null;
    },
    revealBookmark: (name: string): void => {
      const range = doc.bookmarks?.[name];
      if (!range || !blockById(doc, range.start.blockId)) return;
      // Nothing to show if it is in hidden content.
      goTo(range.start, range.whole ? { ...range.start, offset: textOfRuns(blockById(doc, range.start.blockId)!.runs).length } : range.end, "center");
    },
    drawReview: (draw: (tree: LayoutTree) => ReviewDecorations): void => {
      reviewDrawing = draw;
      refreshReviewDecorations();
    },
    revealRect: ({ pageIndex, x, y, height }: Rect): void => paint.ensureVisible({ pageIndex, x, y, height }, "center"),
    revealReview: (id: string): void => {
      const stop = [...placedStops("suggestion"), ...placedStops("comment")].find((s) => s.id === id);
      if (stop) return goToStop(stop);
      const anchor = (review.suggestions.find((s) => s.id === id) ?? review.threads.find((t) => t.id === id))?.anchor;
      if (anchor && blockById(doc, anchor.start.blockId)) return goToStop({ id, ...anchor });
      for (const page of tree.pages) for (const b of page.struck ?? []) {
        if (b.struck!.id === id) return paint.ensureVisible({ pageIndex: page.index, x: b.x, y: b.y, height: placedHeight(b) }, "center");
      }
    },
    scrollToComment: (threadId: string, caret = false): void => {
      const at = review.threads.find((t) => t.id === threadId)?.anchor.start;
      if (caret && at && blockById(doc, at.blockId) && goTo(at, at, "center")) return;
      const rect = at && caretRect(tree, at, scopeAt(at.blockId));
      if (rect) paint.ensureVisible(rect, "center");
    },
    goToReview,
    settleSuggestion,
    selectAll: (): void => {
      const edges = documentEdges(tree, scope());
      if (!edges) return;
      setSelection({ anchor: edges.start, focus: edges.end, all: true });
      proxy.focus();
    },
    getLayoutInfo: (): { pageCount: number; currentPage: number } => {
      const pageCount = tree.pages.length;
      let currentPage = 1;
      if (selection) {
        const r = caretRect(tree, selection.focus, scope());
        if (r) currentPage = r.pageIndex + 1;
      }
      return { pageCount, currentPage };
    },
    getSelectedObjectRect: (): { left: number; top: number; width: number; height: number } | null => {
      // Only images get the floating image toolbar; an equation still shows its
      // selection frame (driven by objectRect directly, not this method).
      if (!selectedIsImage()) return null;
      const r = objectRect(objects(), selectedObject!);
      return r ? pageRectToClient(r.pageIndex, r.x, r.y, r.width, r.height) : null;
    },
    getSelectionAnchorRect: selectionAnchorRect,
    linkAtCaret: (): string | null => (selection ? linkAtPosition(doc, selection.focus) : null),
    getCellSelectionRect: (): { left: number; top: number; width: number; height: number } | null => {
      // Only a MULTI-cell selection (2+ rows/columns) gets the table toolbar — a
      // single cell is just a caret context.
      if (!cellSelection) return null;
      if (cellSelection.anchor.row === cellSelection.focus.row && cellSelection.anchor.col === cellSelection.focus.col) {
        return null;
      }
      const rects = cellSelectionRects();
      if (rects.length === 0) return null;
      // Bounding box of the selection on its first (top-most) page.
      const pageIndex = rects[0]!.pageIndex;
      const same = rects.filter((r) => r.pageIndex === pageIndex);
      const x = Math.min(...same.map((r) => r.x));
      const y = Math.min(...same.map((r) => r.y));
      const x2 = Math.max(...same.map((r) => r.x + r.width));
      const y2 = Math.max(...same.map((r) => r.y + r.height));
      return pageRectToClient(pageIndex, x, y, x2 - x, y2 - y);
    },
    getSelectedEquationRect: (): { left: number; top: number; width: number; height: number } | null => {
      if (!selectedObject || !locateEquation(doc, selectedObject)) return null;
      const r = objectRect(objects(), selectedObject);
      return r ? pageRectToClient(r.pageIndex, r.x, r.y, r.width, r.height) : null;
    },
    getSelectedShapeRect: (): { left: number; top: number; width: number; height: number } | null => {
      if (!selectedIsShape()) return null;
      const r = objectRect(objects(), selectedObject!);
      return r ? pageRectToClient(r.pageIndex, r.x, r.y, r.width, r.height) : null;
    },
    insertTextBox: (): void => insertTextBoxAndEdit(),
    insertShape: (preset: ShapePreset): void => insertShapeAndSelect(preset),
    addTextToSelectedShape: (): boolean => (selectedIsShape() ? startShapeText(selectedObject!) : false),
    editSelectedEquation: (): void => {
      const eq = selectedObject ? locateEquation(doc, selectedObject)?.block : undefined;
      if (!eq) return;
      const blk = eq;
      withEquationEditor(({ showEquationEditor }) =>
        showEquationEditor({
          surfaces,
          editing: true,
          initialDisplay: true,
          initial: blk.equation,
          onApply: (next) => dispatch(editEquationCmd(blk.id, next)),
        }),
      );
    },
    openContentsUpdate,
    openCaptionDialog: () => openCaptionDialog(),
    openHeaderFooter,
    insertPageNumber: (where): void => {
      if (where === "caret") {
        leaveObject();
        return dispatch(insertFieldCmd({ type: "PAGE" }));
      }
      openHeaderFooter(where);
      const end = endOfStory();
      if (activeStory?.band !== where || !end) return;
      setSelection(end);
      dispatch(insertPageNumberLine());
      followCaret();
    },
    openCaptionListDialog: (): void => {
      if (mode === "view" || onlyInText("captions")) return;
      if (options.takesCaptionLists?.() === false) return options.onNotice?.(say("menus.serverTooOldForLists"));
      withReferenceDialogs((d) => d.showCaptionListDialog(referenceDialogHost));
    },
    openCrossReferenceDialog,
    captionListAtCaret: (): string | null =>
      (selection && blockById(doc, selection.focus.blockId)?.style.tocEntry?.tocId) ?? null,
    canNumberEquation,
    numberEquation,
    caretInToc: (): boolean => {
      if (!selection) return false;
      const id = selection.focus.blockId;
      // A populated TOC's entries carry `tocEntry`; an empty/placeholder TOC is just
      // the `tocAnchorBlockId` paragraph — match both so Update is always reachable.
      if (doc.tocAnchorBlockId === id) return true;
      const b = blockById(doc, id);
      return b?.kind === "paragraph" && !!b.style.tocEntry;
    },
    caretInEmptyParagraph: (): boolean => {
      if (!selection || !isCollapsed(selection)) return false;
      const b = blockById(doc, selection.focus.blockId);
      return b?.kind === "paragraph" && textOfRuns(b.runs).length === 0;
    },
    reviewAtCaret: (): { kind: "comment" | "suggestion"; id: string } | null => {
      const suggestion = suggestionAtCaret();
      if (suggestion) return { kind: "suggestion", id: suggestion.id };
      // Only what is marked there: an open one whose words are still in the text.
      const thread = review.threads.find((t) => t.status === "open" && !isCollapsed({ anchor: t.anchor.start, focus: t.anchor.end }) && caretIn(t.anchor));
      return thread ? { kind: "comment", id: thread.id } : null;
    },
    noteAtCaret: (): { kind: "footnote" | "endnote"; id: string } | null =>
      selection ? noteAtPosition(doc, selection.focus) : null,
    citedAtCaret,
    openCitation,
    openSources,
    insertBibliography,
    getSelectedBlockRect: (): { left: number; top: number; width: number; height: number } | null => {
      const r = selectedObject ? objectRect(objects(), selectedObject) : null;
      return r ? pageRectToClient(r.pageIndex, r.x, r.y, r.width, r.height) : null;
    },
    goToNote: (kind: "footnote" | "endnote", id: string): void => {
      // Note bodies are real, indexed page blocks (no story scope), so revealing one
      // is the same set-selection + ensureVisible dance as revealBlock.
      const first = (kind === "footnote" ? doc.footnotes : doc.endnotes)?.[id]?.[0];
      if (!first) return;
      setSelection({ anchor: { blockId: first.id, offset: 0 }, focus: { blockId: first.id, offset: 0 } });
      const rect = caretRect(tree, { blockId: first.id, offset: 0 });
      if (rect) paint.ensureVisible(rect, "center");
    },
    deleteSelectedObject: deleteSelectedObjectInternal,
    setInspectorHighlight: (target: InspectorTarget | null): void => {
      paint.setInspectorRects(target ? inspectorRectsFor(target) : null);
    },
    revealInspectorTarget: (target: InspectorTarget): void => {
      revealInspector(target);
    },
    setInspectorActive: (active: boolean): void => {
      if (active === inspectorActive) return;
      inspectorActive = active;
      if (!active) {
        lastInspectorHover = null;
        paint.setInspectorRects(null);
      }
    },
    setInspectorProbe: (active: boolean): void => {
      if (active === probeActive) return;
      probeActive = active;
      if (!active) { lastProbeKey = ""; options.onInspectorProbe?.(null); }
    },
    search,
    searchNav,
    searchReplaceCurrent,
    searchReplaceAll,
    searchClear,
    undo,
    redo,
    canUndo: (): boolean => mayReplay(undoMgr.nextUndo) && undoMgr.canUndo,
    canRedo: (): boolean => mayReplay(undoMgr.nextRedo) && undoMgr.canRedo,
    holdsText: () => heldTyping?.holds() ?? false,
    destroy(): void {
      destroyed = true;
      keepUnplaced(composed);
      heldTyping?.end();
      for (const child of children) child.destroy();
      remoteReview.stop();
      cancelFormatPainter();
      searchClear();
      closeContextMenu();
      sdtInspector?.close();
      tableProps?.close();
      container.removeEventListener("mousedown", closeSdtPopup);
      container.removeEventListener("wheel", onWheel);
      container.removeEventListener("keydown", keymapHandler);
      container.removeEventListener("keydown", onCropKeyCapture, true);
      container.removeEventListener("contextmenu", onContextMenu);
      container.removeEventListener("keydown", onMenuKey, true);
      container.removeEventListener("pointerdown", onMenuPointer, true);
      container.removeEventListener("mousemove", onSdtHoverMove);
      container.removeEventListener("mouseleave", onSdtHoverLeave);
      if (sdtHoverRaf !== null) {
        cancelAnimationFrame(sdtHoverRaf);
        sdtHoverRaf = null;
      }
      unwatchKeyboard();
      vv?.removeEventListener("resize", onViewportResize);
      vv?.removeEventListener("scroll", onViewportMove);
      window.removeEventListener("scroll", onViewportMove);
      for (const by of ["touchstart", "wheel"]) window.removeEventListener(by, onByHand, { capture: true });
      for (const type of ["focusin", "input"]) container.removeEventListener(type, onField);
      if (pinchRaf !== null) cancelAnimationFrame(pinchRaf);
      pinchRaf = null;
      endPinch();
      container.removeEventListener("touchstart", onPinchStart);
      container.removeEventListener("touchmove", onPinchMove);
      container.removeEventListener("touchend", onPinchEnd);
      container.removeEventListener("touchcancel", onPinchEnd);
      for (const type of GESTURES) container.removeEventListener(type, onGesture);
      if (nudgeAnnounceTimer) clearTimeout(nudgeAnnounceTimer); // drop a pending nudge announce
      if (!options.surfaces) surfaces.dispose();
      fingers?.removeEventListener("change", onPointerKind);
      touch?.destroy();
      touch = null;
      controller.destroy();
      objectFrame.destroy();
      bandHover.destroy();
      spelling.destroy();
      mirror.destroy();
      window.removeEventListener("mousedown", onPressed, true);
      proxy.destroy();
      container.removeEventListener("dragover", onDragOver);
      container.removeEventListener("drop", onDrop);
      paint.destroy();
    },
  };
}
