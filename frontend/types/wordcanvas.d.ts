// Public type surface for the @forevka/wordcanvas (WordCanvas) package.
// Hand-written so the published types stay small, self-contained, and stable
// regardless of internal refactors — no dependency on internal workspace types.

import type { CitationStyleId, Source } from "./citations.js";
import type { ImportWarning } from "./import.js";
import type { TextKey } from "./texts.js";
import type { Block, CharStyle, DocPosition, Document, ParaStyle, Run } from "./model.js";

export type { CitationStyleId, Source } from "./citations.js";
export type { Document } from "./model.js";
export type { TextKey } from "./texts.js";

/** Caller-supplied identity, used for change attribution and presence. */
export interface UserInfo {
  id: string;
  firstName: string;
  lastName: string;
}

/** Whether the author of a comment or suggestion is a name that came with a Word file, where
 *  anybody can write any name, and not somebody who signed in. The id begins with "word:". */
export declare function isFileAuthor(author: Pick<UserInfo, "id">): boolean;

/** One other collaborator currently in the document (online mode). */
export interface Participant {
  siteId: string;
  user?: UserInfo;
}

/** Editor mode: "edit" (raw editing), "suggest" (edits become tracked changes),
 *  or "view" (read-only). The three are mutually exclusive. */
export type EditMode = "edit" | "suggest" | "view";

/** Chrome preset: "ribbon" (default) is the Word-style tabbed ribbon; "minimal"
 *  demotes it to a quiet command bar and routes the rest through the contextual
 *  bar, the Inspector and the command palette. */
export type ChromePreset = "ribbon" | "minimal";

/** A selection/caret in the document (offsets are UTF-16 code units into a
 *  block's concatenated run text). `anchor === focus` is a collapsed caret. */
export interface DocSelection {
  anchor: DocPosition;
  focus: DocPosition;
  /** Preserved X column for Up/Down caret movement; usually ignorable. */
  goalX?: number;
  /** "Select all": what has no letters is meant too, such as a picture above the first line. */
  all?: true;
}

// ===== Review layer (track changes + comments) =============================
// An attributed, anchored overlay on top of the core document. `getReview()`
// returns a snapshot; the `reviewChanged` event carries the full layer.

/** Rich-text comment body — the same style-homogeneous run list the document
 *  uses (so a comment composes/renders like any other content). */
export type Fragment = Run[];

/** A range into the live document; `start === end` is a point (caret) anchor. */
export interface ReviewAnchor {
  start: DocPosition;
  end: DocPosition;
}

export type SuggestionKind = "insert" | "delete" | "format" | "structural";

/** A tracked structural edit (split/merge/block/table op). `op`/`inverse` are the
 *  internal core ops captured at intercept time — opaque on the public surface
 *  (not part of the stable contract); `blockId` is the block the record hangs on. */
export interface StructuralChange {
  op: unknown;
  inverse: unknown;
  blockId: string;
  /** For changes read from a file: their place in the order in which they build on each other. */
  order?: number;
}

/** One tracked change. Text-bearing kinds (insert/delete/format) cover live text;
 *  `structural` records carry a degenerate point anchor + the applied op. */
export interface Suggestion {
  /** Globally unique id. */
  id: string;
  kind: SuggestionKind;
  /** Covers text present in the live document. */
  anchor: ReviewAnchor;
  /** insert and delete only: where its text is, if there is other text between the ends of
   *  `anchor`, which somebody typed there. */
  parts?: ReviewAnchor[];
  /** insert and delete only: text typed right behind it isn't part of it by itself. */
  exact?: boolean;
  /** Attribution (the embedder owns identity; the layer just presents it). */
  author: UserInfo;
  /** Wall-clock ms; display/sort only. */
  createdAt: number;
  /** format only: the applied char-style patch + its inverse (for reject). */
  patch?: Partial<CharStyle>;
  inverse?: Partial<CharStyle>;
  /** format only: style fields that rejecting it clears. */
  inverseUnset?: string[];
  /** structural only: the applied core op, its inverse, and the host block. */
  structural?: StructuralChange;
  /** Optional grouping so related records accept/reject as a unit. */
  groupId?: string;
}

export interface Comment {
  id: string;
  author: UserInfo;
  body: Fragment;
  createdAt: number;
  editedAt?: number;
  /** Resolved identities of users @-mentioned in this comment. */
  mentions?: UserInfo[];
}

export type ThreadStatus = "open" | "resolved";

export interface CommentThread {
  id: string;
  /** Highlighted span; `start === end` ⇒ point comment. */
  anchor: ReviewAnchor;
  /** Where its ends were in text that is deleted, for when that is put back. Keep it as it is. */
  lost?: unknown;
  status: ThreadStatus;
  /** Ordered; `comments[0]` is the root, the rest are replies. */
  comments: Comment[];
}

/** Snapshot of the review overlay (suggestions + comment threads). */
export interface ReviewLayer {
  docId: string;
  /** Core document version these anchors were last rebased to. */
  baseVersion: number;
  suggestions: Suggestion[];
  threads: CommentThread[];
}

// ===== Theming & behavior (see WordCanvasOptions.theme / .behavior) =========

/** Ruler band styling (the strip the horizontal + vertical rulers paint). */
export interface RulerTheme {
  /** Band fill behind the ticks. */
  bg?: string;
  /** The lighter "content area" portion of the band (within the margins). */
  content?: string;
  /** Tick + boundary line color. */
  line?: string;
  /** Number label color. */
  label?: string;
  /** CSS font for the number labels. */
  font?: string;
}

/** Editor color theme — every field optional; omit to keep the built-in value.
 *  Affects the on-screen editor only (exported PDFs keep the built-in look). */
export interface EditorTheme {
  /** Gray gutter behind the pages (the scroll area + ruler troughs). */
  canvasBackground?: string;
  /** Native table gridlines when a cell carries no explicit border. */
  grid?: string;
  /** Drawing-grid overlay mesh (the dotted snap grid). */
  gridMesh?: string;
  /** External hyperlink color. */
  externalLink?: string;
  /** UI accent (band-edit boundary and similar chrome affordances). */
  accent?: string;
  /** Footnote separator rule. */
  footnoteRule?: string;
  /** Non-printing formatting marks (space dots, tab arrows, pilcrows). */
  formattingMark?: string;
  /** TOC dot-leader color. */
  tocLeader?: string;
  /** Placeholder fill for an image whose bitmap hasn't loaded. */
  imagePlaceholder?: string;
  /** Rule between newspaper columns. */
  columnSeparator?: string;
  /** Blinking text caret color. */
  caret?: string;
  /** Find-highlight color. */
  searchHighlight?: string;
  /** The line under a misspelled word (see `spellcheck`). */
  spelling?: string;
  /** Comment pin fill once its thread is resolved. */
  reviewPinResolved?: string;
  /** Comment pin stroke. */
  reviewPinStroke?: string;
  /** Gap (px) between stacked pages. */
  pageGapPx?: number;
  /** Ruler band styling. */
  ruler?: RulerTheme;
}

/** Editor behavior tuning — every field optional. */
export interface EditorBehavior {
  /** Multiplicative zoom step for +/- and Ctrl+wheel. Default 1.1. */
  zoomStep?: number;
  /** Absolute minimum zoom. Default 0.25. */
  zoomMin?: number;
  /** Absolute maximum zoom. Default 5. */
  zoomMax?: number;
  /** Indent / outdent step in px per toolbar press. Default 36. */
  indentStepPx?: number;
  /** Default drawing-grid spacing in px (view.gridSpacingPx still overrides). Default 24. */
  gridSpacingPx?: number;
  /** What the editor may change while somebody types; each is a step of undo of its own.
   *  `false` for nothing. The user can choose otherwise in Settings. */
  autoformat?: AutoformatConfig | false;
}

/** On unless said otherwise, except `ordinals` and `headings`. */
export interface AutoformatConfig {
  /** Straight quotes become curly ones. */
  quotes?: boolean;
  /** `--` becomes a dash. */
  dashes?: boolean;
  /** `(c)`, `(r)`, `(tm)` and `->` become ©, ®, ™ and →. */
  symbols?: boolean;
  /** `1/2`, `1/4` and `3/4` become ½, ¼ and ¾. */
  fractions?: boolean;
  /** The letters of `1st` are raised. Default false. */
  ordinals?: boolean;
  /** Web and e-mail addresses become links. */
  links?: boolean;
  /** `- `, `* ` and `1. ` start a list. */
  lists?: boolean;
  /** `# ` to `###### ` make a heading. Default false. */
  headings?: boolean;
  /** `---` and Enter draw a line. */
  lines?: boolean;
}

// ===== Custom fonts (see WordCanvasOptions.fonts) ===========================

/** Per-style face URLs for a custom font. `regular` is required; a missing
 *  bold/italic/boldItalic falls back to `regular` in both the editor and the
 *  exporters. TTF/OTF only (WOFF2 is not supported). */
export interface CustomFontFaces {
  regular: string;
  bold?: string;
  italic?: string;
  boldItalic?: string;
}

/** One custom font supplied through configuration. */
export interface CustomFontDef {
  /** Family name — stored in the model, shown in the toolbar, AND the render name
   *  (a custom font is never substituted to a built-in clone). */
  family: string;
  /** Per-style face URLs. */
  faces: CustomFontFaces;
  /** Vertical metrics as fractions of em — REQUIRED so the editor and the PDF/DOCX
   *  exporters compute identical line heights (and therefore identical pagination). */
  sizing: { ascent: number; descent: number };
  /** Optional toolbar label (defaults to `family`). */
  label?: string;
}

/** The `fonts` option: register custom fonts and/or hide built-ins from the toolbar. */
export interface FontsConfig {
  /** Original family names (e.g. "Calibri") to hide from the toolbar. Hidden
   *  built-ins stay loaded and resolvable, so a loaded .docx that references them
   *  still renders — this only trims the font dropdown. */
  disableBuiltin?: string[];
  /** Custom fonts to register and offer in the toolbar. */
  fonts?: CustomFontDef[];
}

/** Overrides the LIBRARY's built-in default run/paragraph styles for NEW/blank
 *  documents and the fallback stylesheet — NOT a loaded .docx's own defaults. */
export interface DefaultStyleOverrides {
  /** Body (Normal) font family, e.g. "Times New Roman, serif". */
  fontFamily?: string;
  /** Body font size in px (96 dpi). */
  fontSizePx?: number;
  /** Body text color (any CSS color string). */
  color?: string;
  /** Default paragraph line height (multiplier). */
  lineHeight?: number;
  /** Heading font family (Title/Heading1/Heading2). Omit to keep the built-in. */
  headingFontFamily?: string;
}

/** A ready-made dark-canvas theme (darkens the chrome/gutter; pages stay white
 *  for print fidelity). Spread + tweak it for your own theme. */
export declare const darkCanvasTheme: EditorTheme;

/** Something the editor can do without (see `WordCanvasOptions.features`). */
export type Feature = "captions" | "citations" | "watermark" | "mailMerge" | "compare";
/** Those that are false are left out. */
export type FeatureOptions = Partial<Record<Feature, boolean>>;

// ===== Ribbon customization (see WordCanvasOptions.customizeRibbon) =========

/** Where to place a tab/group/button relative to an existing one (by id). When
 *  the anchor id is absent/omitted, the item is appended at the end. */
export interface RibbonAnchor {
  before?: string;
  after?: string;
}

/** The editor handle handed to a custom ribbon button's `onClick`, plus macro
 *  helpers — read/edit the document at the caret, emit events, open popups. */
export interface RibbonActionContext extends EditorHandle {
  getSelection(): DocSelection | null;
  insertText(text: string): void;
  /** Emit a custom event to the embedder (`wc.on("custom", …)`). */
  emit(name: string, payload?: unknown): void;
  /** Tie a DOM node (removed) or callback (run) to the editor's teardown so an
   *  embedder's popup is cleaned up on destroy(). */
  registerCleanup(target: HTMLElement | (() => void)): void;
}

/** A custom ribbon button. */
export interface RibbonButtonSpec {
  /** Stable id (namespace it, e.g. "myco.macros.upper"). */
  id: string;
  /** Raw innerHTML for the button face — an SVG string, emoji, or text. */
  icon?: string;
  /** Text label (used when `icon` is omitted). */
  label?: string;
  tooltip?: string;
  onClick: (ctx: RibbonActionContext) => void;
  /** Optional pressed-state predicate, re-evaluated on every selection change. */
  active?: (fmt: unknown) => boolean;
  /** Optional enabled predicate; the button greys out when it returns false. */
  enabled?: (fmt: unknown) => boolean;
}

export interface RibbonTabSpec extends RibbonAnchor {
  id: string;
  label: string;
}
export interface RibbonGroupSpec extends RibbonAnchor {
  id: string;
  label: string;
}

/** Ribbon mutation API. Ordering is by id; an unknown id is a no-op with a
 *  console warning. Discover built-in ids with `tabs()`/`groups()`/`items()`. */
export interface RibbonApi {
  tabs(): string[];
  groups(tabId: string): string[];
  items(groupId: string): string[];
  addTab(spec: RibbonTabSpec): void;
  removeTab(id: string): void;
  moveTab(id: string, pos: RibbonAnchor): void;
  addGroup(tabId: string, spec: RibbonGroupSpec): void;
  removeGroup(id: string): void;
  moveGroup(id: string, pos: RibbonAnchor): void;
  addButton(groupId: string, spec: RibbonButtonSpec & RibbonAnchor): void;
  removeItem(id: string): void;
  moveItem(id: string, pos: RibbonAnchor & { toGroup?: string }): void;
}

/** Hook for the `customizeRibbon` option — called once at mount. */
export type CustomizeRibbon = (api: RibbonApi) => void;

/** Options for `makeFloatingDialog` (a draggable, non-blocking panel). */
export interface FloatingDialogOptions {
  backdrop: HTMLElement;
  modal: HTMLElement;
  handle: HTMLElement;
  signal: AbortSignal;
  noDrag?: string;
}

/** Turn a backdrop+modal pair into a draggable, non-blocking floating panel —
 *  a convenience for building config/informational popups from a custom button. */
export declare function makeFloatingDialog(o: FloatingDialogOptions): void;

// ===== Toolbars (see WordCanvasOptions.floatingToolbar / .contextToolbars) ====

/** Formatting and context at the caret, as seen by toolbar predicates. More fields
 *  exist than are listed; these are the stable ones. `null` means mixed. */
export interface CurrentFormat {
  styleId: string | null;
  fontFamily: string | null;
  fontSizePx: number | null;
  lineHeight: number | null;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  strikethrough: boolean;
  highlight: boolean;
  superscript: boolean;
  subscript: boolean;
  align: ParaStyle["align"] | null;
  listKind: "bullet" | "number" | null;
  imageSelected: boolean;
  shapeSelected: boolean;
  inTable: boolean;
  inContentControl: boolean;
}

/** A rectangle in viewport pixels that a floating toolbar is positioned against. */
/** A viewport (client-px) rectangle to anchor against. */
export interface AnchorRect {
  left: number;
  top: number;
  width: number;
  height: number;
}

/** A built-in floating-toolbar control. `"|"` renders a separator. */
export type FloatingToolbarBuiltin =
  | "font"
  | "fontSize"
  | "bold"
  | "italic"
  | "underline"
  | "strikethrough"
  | "color"
  | "highlight"
  | "clearFormat";

/** A custom floating-toolbar button. Its `onClick` receives the same
 *  `RibbonActionContext` a custom ribbon button gets (editor handle + macro
 *  helpers), so the two customization surfaces share button code. */
export interface FloatingToolbarButtonSpec {
  /** Stable id (namespace it to avoid clashes, e.g. "myco.upper"). */
  id: string;
  /** Raw innerHTML for the button face — an SVG string, emoji, or text. */
  icon?: string;
  /** Text label (used when `icon` is omitted). */
  label?: string;
  /** Hover tooltip. */
  tooltip?: string;
  /** Invoked on click with the editor handle + macro helpers. */
  onClick: (ctx: RibbonActionContext) => void;
  /** Optional pressed-state predicate, re-evaluated on every selection change. */
  active?: (fmt: CurrentFormat) => boolean;
}

/** One entry in the floating toolbar: a built-in control id, a `"|"` separator,
 *  or a custom button. */
export type FloatingToolbarItem = FloatingToolbarBuiltin | "|" | FloatingToolbarButtonSpec;

/** The object form of the `floatingToolbar` option (the boolean is shorthand for
 *  `{ enabled }`). */
export interface FloatingToolbarOptions {
  /** Show the toolbar at all. Default true. */
  enabled?: boolean;
  /** Also show it at a collapsed caret (no selection), not only over a range —
   *  Word only shows it on selection, so this is off by default. */
  onCaret?: boolean;
  /** Which controls to show, in order (built-in ids, `"|"` separators, and custom
   *  buttons). Omit for the full built-in set. An empty array falls back to the
   *  default set. */
  buttons?: FloatingToolbarItem[];
}

/** The public `floatingToolbar` option: `false`/`true` toggles the default set,
 *  an object customizes it. */
export type FloatingToolbarConfig = boolean | FloatingToolbarOptions;

/** What the menu for fingers has. `find` comes by itself only where the text can't be changed. */
export type TouchMenuBuiltin = "cut" | "copy" | "paste" | "comment" | "select" | "selectAll" | "find" | "more";

/** The bar with the tools, on phones and tablets. */
export interface TouchBarOptions {
  /** The id of a ribbon button, yours or ours, that is always in view, such as "myco.sign". */
  pinned?: string;
  /** On a phone a document opens to be read: a tap doesn't call up the keyboard, the pencil and a
   *  double tap do. With "writing" a tap does. Default "reading". */
  opens?: "reading" | "writing";
  /** On a phone the page goes to a size at which its text can be read when somebody begins to write, and
   *  back when they are done. Not where you or they have chosen a zoom. Default true. */
  zoomsToWrite?: boolean;
  /** Your buttons for those who can only read, behind "...". */
  forReaders?: RibbonButtonSpec[];
}

/** Selecting with a finger, on phones and tablets. */
export interface TouchOptions {
  /** Holding a word selects it, with two handles and a menu at the text. Default true. With false
   *  a finger only taps and scrolls. */
  selection?: boolean;
  /** What that menu offers, in this order; each only where it can do something. Your own buttons
   *  are those of `floatingToolbar`, without `active`. False for none: then the bar of
   *  `floatingToolbar` stays at the text. */
  menu?: false | (TouchMenuBuiltin | FloatingToolbarButtonSpec)[];
  /** The bar for fingers in place of the ribbon: at the top, and on a phone above the keyboard
   *  while somebody writes. All of the ribbon is behind its "...", with what `customizeRibbon` and
   *  `features` made of it. Default true. With false the ribbon is there as with a mouse. Not with
   *  `view.toolbar: false`. */
  bar?: boolean | TouchBarOptions;
}

/** What an embedder-registered context toolbar sees to decide whether to show and
 *  where to anchor. Mirrors the signals the built-in bars use. */
export interface ToolbarContext {
  /** Character/paragraph format + context flags at the caret (imageSelected,
   *  inTable, inContentControl, …). */
  format: CurrentFormat;
  /** The live selection, or null when the editor isn't focused. */
  selection: DocSelection | null;
  /** True when a non-empty range is selected (vs a bare caret). */
  hasRange: boolean;
  /** The hyperlink URL at the caret, or null. */
  linkUrl: string | null;
  /** Viewport anchor rect of the selection start line / caret (the default anchor). */
  selectionRect(): AnchorRect | null;
  /** Viewport anchor rect of the selected image, or null. */
  objectRect(): AnchorRect | null;
}

/** A custom contextual floating toolbar an embedder registers via the
 *  `contextToolbars` option. Shown (above the selection) whenever `when(ctx)` is
 *  true and no higher-priority toolbar is active. */
export interface ContextToolbarSpec {
  /** Stable id (namespace it, e.g. "myco.table"). */
  id: string;
  /** Higher wins when several contexts are active. Built-ins use image=30,
   *  hyperlink=25, text=20; default 15 keeps custom bars below them. */
  priority?: number;
  /** Show predicate over the current context. */
  when: (ctx: ToolbarContext) => boolean;
  /** Buttons — the same custom-button shape as `floatingToolbar` / the ribbon. */
  buttons: FloatingToolbarButtonSpec[];
  /** Anchor rect resolver; defaults to the selection anchor (`ctx.selectionRect()`). */
  anchor?: (ctx: ToolbarContext) => AnchorRect | null;
}

// ===== Commands (see WordCanvasOptions.commands) ============================

/** The context handed to a command's `run` — identical to a ribbon button's, so
 *  the same macro works from a keystroke, a button, or `handle.runCommand`. */
export type CommandContext = RibbonActionContext;

/** A registered command. `keybinding` is a chord string ("Mod+Shift+K") or an
 *  array of them; omit it for a command that is only invoked programmatically or
 *  wired to a ribbon button by id. */
export interface EditorCommand {
  /** Stable id (namespace it to avoid clashes, e.g. "myco.macros.upper"). */
  id: string;
  /** Human label (for docs / a future command palette). Optional. */
  label?: string;
  /** Keyboard shortcut(s). `Mod` = Ctrl on Windows/Linux, Cmd (Meta) on macOS.
   *  Modifiers: Mod, Ctrl, Alt, Shift, Meta. Key is the final segment, matched
   *  case-insensitively against `KeyboardEvent.key` (e.g. "k", "Enter", "F2",
   *  "ArrowUp", "/"). */
  keybinding?: string | string[];
  /** Invoked with the editor handle + macro helpers. May be async. Synchronous
   *  throws AND rejected promises are caught and logged by the wiring, so one bad
   *  command can't break the keymap. */
  run: (ctx: CommandContext) => void | Promise<void>;
}

// ===== Decorations (see EditorHandle.setDecorations) ========================

/** Shared fields for every decoration. `id` is for the author's own bookkeeping
 *  (dedup / update); the editor doesn't interpret it. `color` is any CSS color. */
export interface DecorationBase {
  id?: string;
  color: string;
  /** Make the decoration interactive: clicking it invokes this instead of placing
   *  a caret, and the pointer shows a `pointer` cursor while hovering it (like a
   *  comment pin). Omit for a purely visual decoration that never intercepts
   *  clicks. `event` carries the click's viewport coordinates. */
  onClick?: (event: { clientX: number; clientY: number }) => void;
}

/** A decoration spanning a document range. `highlight` fills under the text;
 *  `underline` draws a line at the baseline; `box` strokes a rect around it —
 *  both `underline`/`box` render over the text. */
export interface RangeDecoration extends DecorationBase {
  type: "highlight" | "underline" | "box";
  range: DocSelection;
  /** Stroke thickness in px for `underline`/`box` (default 1.6 / 1). */
  thickness?: number;
  /** Fill opacity for `highlight`, 0..1 (default 0.4). */
  opacity?: number;
}

/** A small marker anchored at a single document position (e.g. a footnote-style
 *  number, a status dot). Rendered over the text. */
export interface BadgeDecoration extends DecorationBase {
  type: "badge";
  at: DocPosition;
  /** Short text inside the badge; omit for a plain dot. */
  label?: string;
}

/** One item passed to `setDecorations`. */
export type DecorationSpec = RangeDecoration | BadgeDecoration;

// ===== Custom blocks ========================================================

/** Measurement context passed to a custom block's `measure`. */
export interface CustomBlockMeasureCtx {
  /** The content width (document px) available to the block on its page/section. */
  width: number;
}

/** What `measure` returns — the block's atomic box height for the given width. */
export interface CustomBlockSize {
  height: number;
}

/** The box a custom block is painted into (document px). The canvas context is
 *  already translated to the block's top-left, so paint in local coordinates:
 *  `[0, width] × [0, height]`. */
export interface CustomBlockBox {
  width: number;
  height: number;
}

/** A registered custom block type. `type` is the key stored on a block's
 *  `customType`. */
export interface CustomBlockType {
  /** Unique key; matches `CustomBlock.customType`. */
  type: string;
  /** Measure the block: given the available content width, return its height.
   *  Called during layout; must be a pure function of `data` + width (it feeds
   *  the revision-keyed layout cache). */
  measure(data: unknown, ctx: CustomBlockMeasureCtx): CustomBlockSize;
  /** Paint the block. The canvas context is translated to the block's top-left
   *  (draw in `[0, box.width] × [0, box.height]`) and clipped to the box. Draw
   *  only — never measure text here (paint-never-measures). */
  paint(ctx: CanvasRenderingContext2D, box: CustomBlockBox, data: unknown): void;
  /** OPTIONAL: serialize the block to WordprocessingML for `.docx` export
   *  (return the XML for one block, e.g. a `<w:p>…</w:p>` or `<w:tbl>…`). Omit and
   *  export is lossy — a placeholder empty paragraph is emitted and a warning is
   *  reported. */
  toOOXML?(data: unknown): string;
  /** How to render this block into PDF. Default `"vector"`: `paint()` is replayed
   *  through a Canvas2D→pdfkit shim as crisp vector ops (works headlessly — Node /
   *  ClearScript — with no native canvas). `"raster"` is a reserved escape hatch
   *  for blocks whose `paint()` uses ops the vector shim can't translate (shadows,
   *  filters, pattern fills, image compositing); it will rasterize via a headless
   *  canvas. Until the raster path ships, a `"raster"` block reserves its space in
   *  PDF and reports a warning. */
  pdf?: "vector" | "raster";
}

/** Register a custom block type, page-wide. Returns a disposer that unregisters it. */
export declare function registerBlockType(def: CustomBlockType): () => void;

// ===== CJK / complex-script fonts (see WordCanvasOptions.cjk) ===============

/** East-Asian / CJK + Arabic tuning. Line-breaking between CJK characters and the
 *  kinsoku rules work out of the box (pretext); these only tune the edge cases and
 *  the fonts used for non-Latin scripts. */
export interface CjkConfig {
  /** BCP-47 locale passed to pretext's analyzer (e.g. "ja", "ko", "zh"). Tunes
   *  locale-specific breaking such as Korean word-keep. Absent = language-neutral.
   *  NOTE: pretext's analyzer locale is process-global, so the LAST editor to
   *  mount wins when several use different locales on one page. */
  locale?: string;
  /** Family name of the font to use for CJK runs. Defaults to the bundled CJK
   *  fallback (`NotoSansSC`), so Chinese text measures, renders, and embeds with a
   *  known face out of the box instead of an arbitrary (and server-absent) system
   *  one. Set to a registered custom font's family (see `fonts`) to override it, or
   *  to `""` to opt out and keep the browser's on-screen system fallback (CJK then
   *  renders as tofu in PDF export). */
  fallbackFont?: string;
  /** Family name of the font to use for Arabic runs. Defaults to the bundled Arabic
   *  fallback (`NotoSansArabic`), so Arabic text measures, renders (with correct
   *  contextual joining forms via GSUB), and embeds with a known face out of the box.
   *  Set to a registered custom font's family to override, or `""` to opt out. */
  arabicFallbackFont?: string;
  /** Family name of the font to use for Hebrew runs. Defaults to the bundled Hebrew
   *  fallback (`NotoSansHebrew`), so Hebrew text measures, renders, and embeds with a
   *  known face out of the box instead of rendering as tofu ("x") in PDF export.
   *  Set to a registered custom font's family to override, or `""` to opt out. */
  hebrewFallbackFont?: string;
}

// ===== Collaboration server =================================================

/** What a token is needed for. */
export interface AuthTokenRequest {
  docId: string;
  /** The document does not exist yet: the user is sharing a local one, under an id
   *  the editor just made up. Record who owns it before returning a token. */
  create: boolean;
}
export type GetAuthToken = (request: AuthTokenRequest) => string | Promise<string>;

/** - connecting: first connection under way
 *  - online: in the room and caught up
 *  - reconnecting: the connection dropped a moment ago
 *  - offline: it has stayed down for a while; still retrying
 *  - failed: the server refused us; retrying won't help */
export type ConnectionState = "connecting" | "online" | "reconnecting" | "offline" | "failed";

// ===========================================================================

/** The languages of the interface that come with the editor. */
export type LanguageId = "en" | "uk";

/** A text by the number `{n}` in it, in the forms that `Intl.PluralRules` names for the language. */
export interface Plural {
  zero?: string;
  one?: string;
  two?: string;
  few?: string;
  many?: string;
  other: string;
}

/** Some texts of the interface, by their keys. All keys with their English texts are in `types/texts.d.ts` of the package. */
export type SomeTexts = { readonly [K in TextKey]?: string | Plural };

export interface LanguageOptions {
  /** A language tag, "pl" or "en-GB": dates, numbers and plural forms go by it. If the editor has texts in this language,
   *  it uses them. */
  locale: string;
  /** Your own texts, or a function that loads them. What is missing is as the editor has it, or else in English. */
  texts?: SomeTexts | (() => Promise<SomeTexts>);
}

/** Spelling, from whatever source you like: a service, a dictionary, the browser's extension.
 *  `language` is a tag like "en-US": the text's own, or else `language` below. */
export interface SpellcheckOptions {
  /** Return those of `words` that are misspelled. Each word is asked about once. */
  check(words: string[], language: string): string[] | Promise<string[]>;
  /** Corrections for a misspelled word, best first. Without it, none are offered. */
  suggest?(word: string, language: string): string[] | Promise<string[]>;
  /** The user added a word to the dictionary. Without it, that isn't offered. */
  addWord?(word: string, language: string): void | Promise<void>;
  /** For text that doesn't say what language it is in. Default: that of the page the editor is on, or the browser. */
  language?: string;
}

/** Draws a person: the address of a picture (also a `data:` or `blob:` one), or an element made for this call. With nothing,
 *  the editor shows initials, as it does when the picture doesn't load. */
export type AvatarRenderer = (user: UserInfo, about: AvatarContext) => string | Element | null | undefined;
export interface AvatarContext {
  /** Width and height in CSS pixels. It is cut to a circle. */
  size: number;
  /** The name was in a Word file, where anybody can write any name. Don't show the photo of one of your users for it. */
  fromFile: boolean;
}

export interface WordCanvasOptions {
  /** Element to mount the editor into. */
  container: HTMLElement;
  /** Backend base URL (e.g. "https://api.example.com"). Online iff provided;
   *  omit for a fully offline editor (no sync, publish, or share). */
  backendUrl?: string;
  /** Supply the token that opens a document, signed by your own backend (see
   *  docs/AUTH.md). Called when a document is opened or shared, and again before the
   *  token expires. The editor only passes it on. Needed when the server runs with
   *  AUTH_MODE=token; without it, `user` is taken on trust. */
  getAuthToken?: GetAuthToken;
  /** Open this document on load (online only) — e.g. the id returned by an
   *  upload. Canonical name; `collabId` is the deprecated alias. */
  docId?: string;
  /** @deprecated Use `docId`. Join an existing collaboration session on load. */
  collabId?: string;
  /** Caller-supplied identity (attribution + presence). The embedder owns auth. */
  user?: UserInfo;
  /** Override how a share link is surfaced (default: a built-in dialog). */
  onShareLink?: (url: string, docId: string) => void;
  /** Let the editor reflect a share in the page's address bar as `?collab=<id>`
   *  (default true). Set false when your app owns its routes: the editor then never
   *  touches `history`. Build your own link from the `docId` given to `onShareLink`. */
  manageUrl?: boolean;
  /** Route exports to your own pipeline. When set, the toolbar's Export (PDF /
   *  DOCX) buttons hand the produced file to this callback — a Blob plus raw
   *  bytes, the format, and any export warnings (see SaveEvent) — instead of
   *  triggering a browser download. Return a promise to keep the UI responsive
   *  while you upload. Omit to keep the default download behaviour. (For a fully
   *  custom button, call `exportDocx()` / `exportPdf()` on the instance.) */
  onSave?: SaveHandler;
  /** What becomes of comments and suggestions in the .docx that `onSave` gets. Default
   *  `"reject"`: a clean file without them, as before 0.13. With `"keep"` they are in it as
   *  Word's own comments and tracked changes, and come back when the file is opened again. Use
   *  it when the file is where your app keeps the document. (A download from the toolbar
   *  always keeps them.) */
  saveTracked?: TrackedExport;
  /** Human-readable document name shown in the chrome (top-left of the ribbon,
   *  next to the live save-state indicator). Falls back to the opened .docx
   *  filename, then "Untitled document". Presentational only. */
  documentTitle?: string;
  /** Chrome preset — "ribbon" (default) or "minimal". Switchable at runtime from
   *  File ▸ Settings; this sets the initial value. */
  chrome?: ChromePreset;
  /** Mount as a view-only viewer: the document renders and stays selectable and
   *  copyable, but the editing chrome is hidden and every mutation is a no-op.
   *  In an online session a read-only client still receives live remote edits.
   *  Equivalent to `mode: "view"`. */
  readonly?: boolean;
  /** Initial editor mode: "edit" (default), "suggest" (edits become tracked
   *  changes), or "view" (read-only). Defaults to "view" when `readonly`. */
  mode?: EditMode;
  /** Restrict which modes the user can switch to (constrains the mode picker and
   *  setMode). Omit ⇒ all three. e.g. ["suggest","view"] locks out raw editing. */
  allowedModes?: EditMode[];
  /** Users that can be @-mentioned in comments. The embedder owns this roster;
   *  update it later with `setKnownUsers`. */
  knownUsers?: UserInfo[];
  /** Draw people your way in comments and in the @-mention list: with their photo, or with an avatar library.
   *  Return the address of a picture (also a `data:` or `blob:` one) or a new element, or nothing for the initials that are shown
   *  without this. It is asked again whenever a comment is drawn, so keep what takes long. See docs/EMBEDDING.md. */
  avatar?: AvatarRenderer;
  /** Underline misspelled words, and offer corrections when one is right-clicked. You supply
   *  the spelling: `check` gets the words of the pages on screen, or all when
   *  somebody goes through them with F7, and returns the wrong ones.
   *  For a dictionary in the browser, see `@forevka/wordcanvas/spellcheck`. Off by default,
   *  so no text leaves the page unless you send it somewhere. Change it later with
   *  `setSpellcheck`. */
  spellcheck?: SpellcheckOptions;
  /** Resolve a custom (developer-defined) field's content from your backend. When
   *  set, right-clicking a custom field offers "Update Field (<name>)"; the
   *  callback receives the field's name + verbatim instruction and returns the new
   *  result to splice in (see FieldResult). */
  resolveField?: FieldResolver;
  /** Expose this editor to AI agents over WebMCP (https://webmcp.dev), the standard
   *  `navigator.modelContext` API. `true` registers the full tool set — read &
   *  inspect (including a layout-geometry dump for debugging rendering / text-
   *  placement issues), plus suggestions, comments, and direct edits. Pass an
   *  object to restrict capabilities or namespace the tool names. The WebMCP
   *  polyfill is lazy-loaded only when this is set, so it adds nothing for
   *  embedders that don't opt in. Connect an agent via the WebMCP browser
   *  extension / Chrome DevTools MCP. */
  agentTools?: boolean | AgentToolsOptions;
  /** Where sources come from and how they are cited, besides what the document holds.
   *  Citing works without it. */
  citations?: CitationsOptions;
  /** Initial view-chrome state — what the reader sees on open (rulers, grid,
   *  panels, ribbon, status bar, the Export buttons, zoom). Omit any field to keep
   *  its default. See WordCanvasViewOptions. */
  view?: WordCanvasViewOptions;
  /** The language of the interface: "en" (default), "uk", which is only loaded when chosen, or texts of your own:
   *  `{ locale: "pl", texts: { "common.close": "Zamknij" } }`. What is missing is in English. It has nothing to do with the
   *  language of the document: captions, for example, go by that. It counts for all editors on the page, and is chosen
   *  when an editor is made; without it, the page keeps the language it has. See docs/EMBEDDING.md. */
  language?: LanguageId | LanguageOptions;
  /** Color theme — pass a (partial) `EditorTheme` to recolor the editor chrome:
   *  the gray canvas/gutter, gridlines, hyperlink/accent colors, formatting marks,
   *  TOC leaders, rulers, caret, etc. Omit any field to keep its built-in value.
   *  A ready-made `darkCanvasTheme` is exported to spread + tweak. Affects the
   *  on-screen editor only (exported PDFs keep the built-in look). */
  theme?: EditorTheme;
  /** Override the LIBRARY's built-in default run/paragraph styles (body font,
   *  size, color, line height, heading font) for NEW/blank documents and the
   *  fallback stylesheet. IMPORTANT: a loaded .docx keeps its OWN defaults
   *  (w:docDefaults / Normal) — set defaults there, or here, not both. */
  overrideDefaultStyles?: DefaultStyleOverrides;
  /** Behavior tuning: zoom step (default 1.1), zoom clamp (0.25–5), indent step
   *  (36px), and default drawing-grid spacing (24px; `view.gridSpacingPx` wins). */
  behavior?: EditorBehavior;
  /** Supply your OWN fonts, loaded from URLs at runtime. Each custom font needs a
   *  `family` (stored in the model + shown in the toolbar), per-style face URLs
   *  (`regular` required; the rest fall back to it), and REQUIRED `sizing`
   *  ({ ascent, descent } as fractions of em) so the editor and the PDF/DOCX
   *  exporters paginate identically. `disableBuiltin` hides built-ins (by original
   *  name, e.g. "Calibri") from the toolbar only. TTF/OTF only; font hosts must
   *  allow CORS. */
  fonts?: FontsConfig;
  /** Customize the ribbon toolbar. Called once at mount with a `RibbonApi` to
   *  reorder/remove built-in tabs/groups/buttons (by id — discover them with
   *  `api.tabs()/groups()/items()`) and add your own tabs, groups, and buttons.
   *  A custom button's `onClick` gets a `RibbonActionContext` (the editor handle +
   *  `getSelection`/`insertText`/`emit`/`registerCleanup`) — for macros, config
   *  popups, and informational popups. */
  customizeRibbon?: CustomizeRibbon;
  /** Leave whole features out: with `false`, nothing in the editor offers to make one. What a
   *  document already has stays, and can be deleted. All are on by default. `captions` is captions,
   *  their lists, cross-references, equation numbers and heading numbers; `mailMerge` is the
   *  Mailings tab; `compare` is Review ▸ Compare and "Compare with now" of the version history;
   *  `citations` is sources, citations and bibliographies; `watermark` is Layout ▸ Watermark, which
   *  only removes one then. Your own calls, such as `compareWith()`, work
   *  all the same. Change it later with `setFeatures`. */
  features?: FeatureOptions;
  /** Somebody used one of these features: put in a caption, list, cross-reference, number,
   *  citation, bibliography or watermark, finished letters, or opened a comparison. Called at most once for each while this editor
   *  lives, and never for undo, an opened file or what others do. */
  onFeatureUsed?: (feature: Feature) => void;
  /** Track first-load progress so you can show a loader while the big chunks
   *  stream. Fires for the editor JS chunk download (`phase: "bundle"`,
   *  indeterminate) and the bundled font fetch (`phase: "fonts"`, the dominant
   *  ~9 MB cost — counted file by file), then once at `phase: "ready"`
   *  with `percent: 1`. Read `percent` (0..1, monotonic) to drive a progress bar. */
  onLoadProgress?: (progress: LoadProgress) => void;
  /** Develop mode (default false). When true, the ribbon gains a dedicated
   *  **Developer** tab whose "Inspect Document Tree" button opens a floating
   *  devtools-style panel: it renders the parsed `Document` model as a navigable
   *  tree, highlights a node's painted region on hover, reveals the matching tree
   *  node when you hover the canvas, and shows each node's properties + raw JSON.
   *  Purely a debugging aid — it adds no chrome and runs nothing until the
   *  developer opens it from that tab. Leave off for production embeds. */
  develop?: boolean;
  /** Show the "Organize Pages" button (Layout tab) that opens the visual
   *  page-reorder overlay — drag page thumbnails to re-sequence sections. It
   *  reorders whole page-break/section-delimited groups, so content is never
   *  split. Default true; set false to hide it. */
  organizePages?: boolean;
  /** Floating mini-toolbar above a text selection (Word's selection toolbar) —
   *  quick Bold/Italic/Underline/Strikethrough, font family & size, text colour,
   *  highlight, and clear-formatting, positioned at the selection so common
   *  formatting is one click away without moving to the ribbon.
   *
   *  Pass `true`/`false` to toggle the default set, or an object to customize:
   *  `enabled` (default true), `onCaret` (also show at a bare caret, default
   *  false), and `buttons` (which controls appear + their order — built-in ids
   *  `"font" | "fontSize" | "bold" | "italic" | "underline" | "strikethrough" |
   *  "color" | "highlight" | "clearFormat"`, `"|"` separators, and your own custom
   *  buttons `{ id, icon|label, tooltip?, onClick, active? }` whose `onClick` gets
   *  the same context as a custom ribbon button). Never shown in view-only mode. */
  floatingToolbar?: FloatingToolbarConfig;
  /** Selecting with a finger, and the menu that then stands at the text. Only on phones and
   *  tablets, where a finger is the main way to point. */
  touch?: TouchOptions;
  /** Register custom **contextual floating toolbars** shown for your own contexts,
   *  alongside the built-in image / hyperlink / text-selection bars. Each spec has a
   *  `when(ctx)` predicate (over the current `ToolbarContext`), `buttons` (the same
   *  custom-button shape as `floatingToolbar`), an optional `priority` (built-ins are
   *  30/25/20; default 15), and an optional `anchor(ctx)` (defaults to the selection).
   *  The manager shows only the single highest-priority active toolbar. */
  contextToolbars?: ContextToolbarSpec[];
  /** CJK (Chinese/Japanese/Korean) tuning. Line-breaking and kinsoku work without
   *  config; set `cjk.locale` ("ja"/"ko"/"zh") to tune locale-specific breaking,
   *  and `cjk.fallbackFont` to a registered `fonts` family so CJK glyphs measure,
   *  export, and embed with a known font instead of an arbitrary system one. */
  cjk?: CjkConfig;
  /** Register custom commands and (optionally) bind keyboard shortcuts to them —
   *  the additive, fork-free way to add editor behavior. Each command's `run`
   *  receives the same `CommandContext` (== `RibbonActionContext`) a custom
   *  ribbon button gets, so a macro is interchangeable between a keystroke, a
   *  button, and `handle.runCommand(id)`. Bindings use "Mod+Shift+K" syntax
   *  (`Mod` = Ctrl on Windows/Linux, Cmd on macOS); the built-in editing chords
   *  (Ctrl+B/I/U/Z/Y, Ctrl+Enter) always take precedence; the editor's other
   *  shortcuts give way to yours. */
  commands?: EditorCommand[];
}

/** Initial view-chrome state (see WordCanvasOptions.view). Every field is
 *  optional; omit one to keep its built-in default. */
export interface WordCanvasViewOptions {
  /** Show the horizontal ruler. Default true (always hidden in readonly). */
  ruler?: boolean;
  /** Show the vertical ruler. Default true (always hidden in readonly). */
  verticalRuler?: boolean;
  /** Show the drawing-grid overlay on every page. Default false. */
  grid?: boolean;
  /** Snap dragged anchored objects to the grid. Default false. */
  snapToGrid?: boolean;
  /** Grid step in document px (96dpi). Default 24 (1/4 inch). */
  gridSpacingPx?: number;
  /** Show non-printing formatting marks (spaces, tabs, paragraph ends, line
   *  breaks) on open. Default false. */
  formattingMarks?: boolean;
  /** Open the Outline / navigation pane (left drawer). Default true. */
  outline?: boolean;
  /** Open the Bookmarks panel. Default false. */
  bookmarks?: boolean;
  /** Open the Review pane (track changes + comments). Default false. */
  reviewPane?: boolean;
  /** Open the Activity panel (online only — who edited & when). Default false. */
  activity?: boolean;
  /** Show the ribbon toolbar. Default true (always hidden in readonly). When
   *  false the editor stays fully editable but chromeless. */
  toolbar?: boolean;
  /** Start with the ribbon body collapsed (tab strip stays). Default false. */
  ribbonCollapsed?: boolean;
  /** Show the status bar (page/word count + zoom). Default true. */
  statusBar?: boolean;
  /** Show the File ▸ Export **PDF** button. Default true. Set false when the
   *  embedder ships its own export/save pipeline (e.g. via `onSave` or the
   *  `exportPdf()` method) and doesn't want the built-in button. */
  exportPdf?: boolean;
  /** Show the File ▸ Export **DOCX** button. Default true. Set false when the
   *  embedder ships its own export/save pipeline (e.g. via `onSave` or the
   *  `exportDocx()` method) and doesn't want the built-in button. */
  exportDocx?: boolean;
  /** Show File ▸ Export ▸ More: a web page, Markdown or plain text, as a download. By default
   *  shown if one of the two buttons above is. */
  exportText?: boolean;
  /** File ▸ Print and Ctrl+P. Default true. Set false to leave printing to your own UI (the
   *  `print()` method keeps working) or Ctrl+P to the browser. */
  print?: boolean;
  /** Initial presentational zoom (1 = 100%, clamped to [0.25, 5]). Default 1. */
  zoom?: number;
}

/** First-load progress (see WordCanvasOptions.onLoadProgress). */
export interface LoadProgress {
  /** Coarse stage: "bundle" = downloading the editor JS chunk (indeterminate —
   *  a dynamic import can't be byte-measured); "fonts" = fetching the bundled
   *  fonts (measurable); "ready" = mount complete. */
  phase: "bundle" | "fonts" | "ready";
  /** Overall startup progress, 0..1, monotonic. Drive a progress bar with this. */
  percent: number;
  /** Font files fetched / total in the "fonts" phase, both 0 while there is nothing to
   *  count. Informational: use `percent` for a progress bar. */
  loaded: number;
  total: number;
}

/** What the host gives for citing sources (see WordCanvasOptions.citations). */
export interface CitationsOptions {
  /** Finds sources by a DOI, an ISBN, an arXiv id, a web address or a title. The editor makes no
   *  request of its own: without this, it does not offer to look a source up. */
  lookup?: (query: string) => Promise<Source[]>;
  /** The user's own sources, which the host keeps for all of their documents: to cite from, and
   *  to save a document's sources to. */
  library?: {
    list(query?: string): Promise<Source[]>;
    add(source: Source): Promise<void>;
  };
  /** The citation styles to choose from. All of them if left out. */
  styles?: CitationStyleId[];
  /** The style of a document that cites nothing yet. Default: "apa". */
  defaultStyle?: CitationStyleId;
}

/** Opt-in WebMCP agent tooling (see WordCanvasOptions.agentTools). */
export interface AgentToolsOptions {
  /** Which tool buckets to register. Default: all three.
   *  - `read`  — read & inspect (get_document, get_selection, search_document,
   *    inspect_layout, get_document_stats);
   *  - `suggest` — set_mode, comments, tracked-change suggestions, accept/reject;
   *  - `edit`  — replace_text, insert_text, format_text, set_alignment,
   *    select_range, undo/redo, set_document. */
  capabilities?: ("read" | "suggest" | "edit")[];
  /** Optional prefix so several editors on one page don't collide
   *  (e.g. "doc1" → "doc1_get_document"). */
  name?: string;
}

/** Request passed to a custom-field resolver (see WordCanvasOptions.resolveField). */
export interface FieldResolveRequest {
  /** The field's id within the document. */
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
 *    styles come through (media survives export);
 *  - or an **OOXML fragment string** (w:p / w:tbl, or a w:document) for simple,
 *    text-only results (no embedded media). */
export type FieldResult = string | ArrayBuffer | Uint8Array | Blob;

/** Host hook producing a field's result for a resolve request. */
export type FieldResolver = (req: FieldResolveRequest) => Promise<FieldResult>;

/** The file format an export/save produces. */
export type SaveFormat = "docx" | "pdf";

/** A deduplicated lossy-mapping note from an export. `count` = times it fired. */
export interface ExportWarning {
  code: string;
  detail?: string;
  count: number;
}

/** Payload handed to a host `onSave` handler when the user triggers an export
 *  while `onSave` is configured (see WordCanvasOptions.onSave). */
export interface SaveEvent {
  /** The exported file as a Blob with the correct MIME type set. */
  blob: Blob;
  /** The same file content as raw bytes (handy for FormData / a Node Buffer). */
  bytes: Uint8Array;
  /** Which format the user exported. */
  format: SaveFormat;
  /** Deduplicated lossy-mapping notes from the export (usually empty). */
  warnings: ExportWarning[];
}

/** Host hook invoked instead of the built-in download when the user exports. */
export type SaveHandler = (event: SaveEvent) => void | Promise<void>;

/** What to render into a child-document surface (see WordCanvas.createChild). */
export type ChildContent =
  | { kind: "blocks"; blocks: Block[] }
  | { kind: "fragment"; fragment: { blocks: { runs: Run[]; style: ParaStyle }[]; inline?: boolean } }
  | { kind: "runs"; runs: Run[]; paraStyle?: ParaStyle }
  /** Body OOXML (w:p / w:tbl, or a w:document). Media-free (no images by r:id). */
  | { kind: "ooxml"; ooxml: string }
  /** A real sample of a named style ("AaBbCc" in the style's resolved formatting). */
  | { kind: "styleSample"; styleId: string; sampleText?: string };

export interface ChildRenderOptions {
  /** Layout/wrap width in CSS px. Default: target.clientWidth. */
  widthPx?: number;
  /** Child section margins (all sides), CSS px. Default 0. */
  padding?: number;
  /** Cap the displayed height; content beyond it is clipped. */
  maxHeightPx?: number;
  /** Fixed presentational scale (1 = 100%). Ignored when `fit` is set. */
  zoom?: number;
  /** Auto-scale the content to fit `widthPx` × `maxHeightPx` (compact swatches). */
  fit?: boolean;
}

/** A live interactive editor over a child slice (canvas-native editing). */
export interface ChildEditorHandle {
  /** The edited content as model blocks (hand back to splice into the parent). */
  getBlocks(): Block[];
  getDocument(): Document;
  /** Insert an image at the caret. The bytes are registered in the parent
   *  document's shared media store (content-addressed), so the image renders here,
   *  survives serialize/export, and resolves after commit-back. Dimensions default
   *  to the image's natural size. */
  insertImage(bytes: Uint8Array, mime: string, opts?: { widthPx?: number; heightPx?: number }): Promise<void>;
  destroy(): void;
}

/** A lightweight sibling document that shares the parent editor's live styles,
 *  fonts and theme and renders/edits a content slice on canvas. */
export interface ChildDocument {
  /** Paint a static preview of `content` into `target`. Safe to call repeatedly. */
  render(target: HTMLElement, content: ChildContent, opts?: ChildRenderOptions): void;
  /** Mount an interactive editor over `content` inside `target`. */
  mountEditor(target: HTMLElement, content: ChildContent, opts?: ChildRenderOptions): ChildEditorHandle;
  /** Tear down every surface/editor this child created. */
  destroy(): void;
}

/** Event name → payload, for `on(...)`/`off(...)`. */
export interface WordCanvasEventMap {
  ready: Record<string, never>;
  shared: { docId: string; url: string };
  userEntered: { siteId: string; user?: UserInfo };
  userLeave: { siteId: string; user?: UserInfo };
  presence: { participants: Participant[] };
  /** The editor mode changed (picker or setMode). */
  modeChanged: { mode: EditMode };
  /** The review overlay changed (suggestion/comment added, resolved, rebased).
   *  Carries the full layer so panels can re-render. */
  reviewChanged: { review: ReviewLayer };
  /** The connection to the server changed, or edits were confirmed. `pending` counts
   *  edits and comments the server does not have yet. */
  connectionChanged: { state: ConnectionState; pending: number };
  /** The server refused the user: 401 (no valid token; sign in again) or 403 (not
   *  allowed). `docId` is null when sharing a new document was refused. */
  authError: { docId: string | null; status: 401 | 403; message: string };
  /** The server refused a comment, a reply, a suggestion or something done with one (`other`,
   *  such as resolving it). `status` is 403 for missing rights, 429 for a limit, and the like. If
   *  it had text, `text` is what this user wrote. The page still shows it, as a draft or in a
   *  message, but it is nowhere else: `settled` resolves once the user has sent it again, copied
   *  it or discarded it. A refused edit of the text ends the connection instead: see
   *  `connectionChanged`, with the state `failed`. */
  refused: { docId: string; status: number; message: string; what: "comment" | "reply" | "suggestion" | "other"; text?: string; settled?: Promise<void> };
  /** The document named by `docId` could not be opened. The editor shows an empty,
   *  view-only page. */
  loadError: { docId: string; status?: number; message: string };
  /** A .docx was opened, from the toolbar or with `openDocx`. The warnings say what in it is shown
   *  or saved differently. With one that has the code "changes-accepted", tracked changes couldn't be
   *  kept: ask before you write the document back over the file. */
  imported: { warnings: ImportWarning[] };
  /** A custom ribbon button emitted an event via `ctx.emit(name, payload)`. */
  custom: { name: string; payload?: unknown };
}

/** One difference between two documents. */
export interface CompareChange {
  /** "other": something that has no tracked change in Word; `what` says what. */
  kind: "insert" | "delete" | "replace" | "format" | "move" | "other";
  where: "body" | "header" | "footer" | "footnote" | "endnote";
  /** What was there and what there is now, shortened. A line for each paragraph. */
  before: string;
  after: string;
  /** Where it begins in the document that has both versions; `from` is where moved text was. */
  at: DocPosition;
  from?: DocPosition;
  what?: "tableFormat" | "objectFormat" | "pageSetup" | "contents" | "watermark";
  /** For "format": what it was and is, as far as it differs. */
  text?: { before: Partial<CharStyle>; after: Partial<CharStyle> };
  paragraph?: { before: Partial<ParaStyle>; after: Partial<ParaStyle> };
}

/** What a comparison found (see `compareWith`). */
export interface CompareResult {
  changes: CompareChange[];
  /** Both versions in one Word file, where every difference is a tracked change. */
  exportDocx(): Promise<Blob>;
  /** Close the view, if the user hasn't yet. */
  close(): void;
}

/** Handle resolved once the editor is mounted (via `whenReady()`). */
/** What `exportText` can write. */
export type TextFormat = "txt" | "md" | "html";
/** What an export does with suggestions: see EditorHandle.exportDocx. */
export type TrackedExport = "reject" | "accept" | "keep";
export interface ExportDocxOptions {
  tracked?: TrackedExport;
}

export interface EditorHandle {
  /** Snapshot of the current document (plain data). */
  getDocument(): Document;
  /** Create a child document sharing this editor's live styles/fonts/theme. */
  createChild(): ChildDocument;
  /** Replace the open document with a programmatically-built one (e.g. a
   *  DocumentBuilder result). Cloned; drops undo history and any live collab
   *  session; preserves zoom + scroll. */
  setDocument(doc: Document): void;
  /** Open a .docx (auto-publishes when online); resolves when loaded. */
  openDocx(file: File | ArrayBuffer): Promise<void>;
  /** Export the current document to a .docx Blob. `tracked` says what becomes of
   *  suggestions: "reject" (the default) gives the original without them, "accept" the text
   *  with all of them, and "keep" writes them and the comments as Word's own tracked changes
   *  and comments, as the toolbar's Export does. For a custom Save button. */
  exportDocx(options?: ExportDocxOptions): Promise<Blob>;
  /** Export the current document to a PDF Blob (see `exportDocx`). */
  exportPdf(): Promise<Blob>;
  /** Export the current document as plain text ("txt"), Markdown ("md") or one web page with
   *  its styles and pictures in it ("html"), without suggestions. Markdown leaves pictures
   *  out but for their description. */
  exportText(format: TextFormat): Promise<Blob>;
  /** Open the browser's print dialog on the PDF. In Firefox and Safari the PDF opens in a new
   *  tab instead, so call it from a click. */
  print(): Promise<void>;
  /** Show what is different in another document, or a Word file, over the editor: this one is
   *  the older version, the other the newer. The document stays as it is; suggestions in either
   *  count as accepted. Resolves when the result is shown. */
  compareWith(other: Document | ArrayBuffer | File): Promise<CompareResult>;
  /** Open the version history beside the document (online, with the toolbar), for a menu of your
   *  own. False if there is none, or if the user may not see it. */
  showHistory(): boolean;
  /** Publish the current document and resolve its shareable link (online only). */
  share(): Promise<string>;
  getDocId(): string | null;
  getShareLink(): string | null;
  /** The current selection/caret, or null when the editor isn't focused. */
  getSelection(): DocSelection | null;
  /** Put the keyboard into the text: at the caret, or at the start if there is none yet. */
  focus(): void;
  /** Insert plain text at the caret, replacing any selection. */
  insertText(text: string): void;
  // ---- review layer (track changes + comments) ----------------------------
  /** The current editor mode. */
  getMode(): EditMode;
  /** Switch mode; returns false if the mode isn't allowed. */
  setMode(mode: EditMode): boolean;
  /** Snapshot of the review overlay (suggestions + comment threads). */
  getReview(): ReviewLayer;
  /** The effective @-mentionable roster (configured base + live editors). */
  getKnownUsers(): UserInfo[];
  /** Replace the configured base roster (live editors stay merged on top). */
  setKnownUsers(users: UserInfo[]): void;
  /** The document has another name now. The next downloads get it. */
  setDocumentTitle(title: string): void;
  /** Turn spellcheck on with another source, or off with null. */
  setSpellcheck(spellcheck: SpellcheckOptions | null): void;
  /** Leave other features out. Replaces what `features` or the last call said. */
  setFeatures(features: FeatureOptions): void;
  acceptSuggestion(id: string): void;
  rejectSuggestion(id: string): void;
  acceptAllSuggestions(): void;
  rejectAllSuggestions(): void;
  /** Add a comment thread anchored to the current selection. Returns the thread
   *  id, or null if there's no selection. */
  addComment(body: Fragment, mentions?: UserInfo[]): string | null;
  replyToComment(threadId: string, body: Fragment, mentions?: UserInfo[]): void;
  resolveThread(threadId: string, resolved?: boolean): void;
  /** Open the review pane at a comment, and scroll to the text it is about if that is still there. For a
   *  link or a notification: it waits for the document and its comments, and leaves the caret and the
   *  keyboard where they are. False if there is no such thread, if the user may not see comments, or if the
   *  document can't be opened or its comments don't come within a minute. */
  showComment(threadId: string): Promise<boolean>;
  /** Run a registered custom command by id (see the `commands` option). Returns
   *  false if no command with that id was registered. */
  runCommand(id: string): boolean;
  /** Replace a registered custom block's `data` and re-render it — an undoable
   *  edit that bumps only that block's revision (no full-document rebuild). Use it
   *  to feed asynchronously-fetched data into a block: insert it in a loading
   *  state, then call this when the data arrives. `data` must be JSON-serializable
   *  (like the block itself). No-op if `id` isn't a custom block. */
  setCustomBlockData(id: string, data: unknown): void;
  /** Draw custom paint-only overlays at document coordinates (highlight a range,
   *  underline/box it, or badge a position). Replaces the whole set; the editor
   *  re-resolves them against the layout after every edit so they never go stale. */
  setDecorations(specs: DecorationSpec[]): void;
  /** Remove all custom decorations (sugar for `setDecorations([])`). */
  clearDecorations(): void;
  /** Force a re-resolve + repaint of the current decorations — call it if you
   *  mutated a decoration spec object in place instead of passing a fresh array. */
  invalidateDecorations(): void;
  destroy(): void;
}

export declare class WordCanvas {
  constructor(opts: WordCanvasOptions);
  /** Subscribe to a collaboration event. Returns an unsubscribe function. */
  on<E extends keyof WordCanvasEventMap>(event: E, handler: (data: WordCanvasEventMap[E]) => void): () => void;
  /** Unsubscribe a handler previously passed to `on()`. */
  off<E extends keyof WordCanvasEventMap>(event: E, handler: (data: WordCanvasEventMap[E]) => void): void;
  /** Resolves once the editor is mounted and ready. */
  whenReady(): Promise<EditorHandle>;
  /** Create a child document that shares this editor's live styles, fonts and
   *  theme — render a real, document-styled preview of a content slice onto a
   *  canvas (instead of an HTML approximation), or mount a canvas-native editor
   *  over a slice. Returned synchronously; render() before ready is buffered.
   *  (mountEditor() requires the editor to be ready — await whenReady() first.) */
  createChild(): ChildDocument;
  /** Open a .docx. When online, auto-publishes it and surfaces a share link. */
  openDocx(file: File | ArrayBuffer): Promise<void>;
  /** Export the current document to a .docx Blob. `tracked` says what becomes of
   *  suggestions: "reject" (the default) gives the original without them, "accept" the text
   *  with all of them, and "keep" writes them and the comments as Word's own tracked changes
   *  and comments, as the toolbar's Export does. For a custom Save button. */
  exportDocx(options?: ExportDocxOptions): Promise<Blob>;
  /** Export the current document to a PDF Blob (see `exportDocx`). */
  exportPdf(): Promise<Blob>;
  /** Export the current document as plain text ("txt"), Markdown ("md") or one web page with
   *  its styles and pictures in it ("html"), without suggestions. Markdown leaves pictures
   *  out but for their description. */
  exportText(format: TextFormat): Promise<Blob>;
  /** Open the browser's print dialog on the PDF. In Firefox and Safari the PDF opens in a new
   *  tab instead, so call it from a click. */
  print(): Promise<void>;
  /** Show what is different in another document, or a Word file, over the editor: this one is
   *  the older version, the other the newer. The document stays as it is; suggestions in either
   *  count as accepted. Resolves when the result is shown. */
  compareWith(other: Document | ArrayBuffer | File): Promise<CompareResult>;
  /** Open the version history beside the document (online, with the toolbar), for a menu of your
   *  own. False if there is none, or if the user may not see it. */
  showHistory(): Promise<boolean>;
  /** Replace the open document with a programmatically-built one (e.g. a
   *  DocumentBuilder result). The input is cloned. Like openDocx, this starts a
   *  NEW document: undo history and any live collab session are dropped (the
   *  next share() forks). Zoom and scroll are preserved, so calling this on
   *  every data change gives a stable live preview. */
  setDocument(doc: Document): Promise<void>;
  /** Publish the current document and resolve its shareable link (online only). */
  share(): Promise<string>;
  // ---- review layer (track changes + comments) ----------------------------
  /** Current editor mode. Returns null before the editor is ready. */
  getMode(): EditMode | null;
  /** Switch mode. Resolves to false if the mode isn't allowed (or not ready). */
  setMode(mode: EditMode): Promise<boolean>;
  /** Snapshot of the review overlay (suggestions + comment threads). */
  getReview(): Promise<ReviewLayer>;
  /** The effective @-mentionable roster (configured base + live editors). */
  getKnownUsers(): Promise<UserInfo[]>;
  /** Replace the configured base roster (live editors stay merged on top). */
  setKnownUsers(users: UserInfo[]): Promise<void>;
  /** The document has another name now. The next downloads get it. */
  setDocumentTitle(title: string): Promise<void>;
  /** Turn spellcheck on with another source, or off with null. */
  setSpellcheck(spellcheck: SpellcheckOptions | null): Promise<void>;
  /** Leave other features out. Replaces what `features` or the last call said. */
  setFeatures(features: FeatureOptions): Promise<void>;
  acceptSuggestion(id: string): Promise<void>;
  rejectSuggestion(id: string): Promise<void>;
  acceptAllSuggestions(): Promise<void>;
  rejectAllSuggestions(): Promise<void>;
  /** Add a comment thread anchored to the current selection. Resolves to the
   *  thread id, or null if there's no selection. */
  addComment(body: Fragment, mentions?: UserInfo[]): Promise<string | null>;
  replyToComment(threadId: string, body: Fragment, mentions?: UserInfo[]): Promise<void>;
  resolveThread(threadId: string, resolved?: boolean): Promise<void>;
  /** Open the review pane at a comment, and scroll to the text it is about if that is still there. For a
   *  link or a notification: it waits for the document and its comments, and leaves the caret and the
   *  keyboard where they are. False if there is no such thread, if the user may not see comments, or if the
   *  document can't be opened or its comments don't come within a minute. */
  showComment(threadId: string): Promise<boolean>;
  /** Current selection/caret. Returns null before ready or when unfocused. */
  getSelection(): DocSelection | null;
  /** Put the keyboard into the text: at the caret, or at the start if there is none yet. */
  focus(): Promise<void>;
  /** Insert plain text at the caret (replacing any selection). */
  insertText(text: string): Promise<void>;
  getDocId(): string | null;
  getShareLink(): string | null;
  destroy(): void;
}
