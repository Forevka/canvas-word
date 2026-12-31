// Runtime config bridge between the WordCanvas wrapper and the editor app
// module. WordCanvas builds a runtime and passes it to mountEditorApp(runtime),
// which mounts one editor and calls onReady with a handle. The runtime is a plain
// per-call value (no module singleton), so multiple editors coexist on one page.

import type { SpellcheckOptions } from "../spellcheck/spellcheck";
import type { CitationsOptions } from "../ui/citations/host";
import type { AvatarRenderer } from "../review/avatar";
import type { GetAuthToken } from "../sync/backend";
import type { ConnectionState } from "../sync/SyncClient";
import type { ImportWarning } from "../import/docx/types";
import type { CompareChange, DocSelection, Document, Fragment, ReviewLayer, UserInfo } from "@cw/shared";
import type { ChildDocument, EditMode, FieldResolver } from "../index";
import type { DecorationSpec } from "../decorations";
import type { ExportWarning } from "../export/exportDocument";
import type { ChromePreset, CjkConfig, ContextToolbarSpec, DefaultStyleOverrides, EditorBehavior, EditorTheme, FloatingToolbarConfig, FontsConfig, TouchOptions } from "../config";
import type { CustomizeRibbon } from "../ribbon";
import type { Feature, FeatureOptions } from "../features";
import type { EditorCommand } from "../commands";
import type { LoadProgress } from "./loadProgress";

export type { EditMode, FieldResolver };

/** The file format an export/save produces. */
export type SaveFormat = "docx" | "pdf";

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

/** Opt-in WebMCP agent tooling. `true` registers all tool buckets; an object
 *  restricts capabilities or namespaces tool names. */
export interface AgentToolsOptions {
  /** Which tool buckets to register. Default: all three.
   *  read = read & inspect (incl. layout dump); suggest = suggestions + comments;
   *  edit = direct text/format edits. */
  capabilities?: ("read" | "suggest" | "edit")[];
  /** Optional prefix so several editors on one page don't collide (e.g. "doc1"
   *  → "doc1_get_document"). */
  name?: string;
}

/** Initial view-chrome state — what the reader sees on open. Every field is
 *  optional; omit one to keep its built-in default. Lets an embedder fully
 *  configure the surface (panels, rulers, grid, ribbon, zoom) per mount. */
export interface WordCanvasViewOptions {
  // ----- rulers & grid -----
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
  // ----- side panels & drawers -----
  /** Open the Outline / navigation pane (left drawer). Default true. */
  outline?: boolean;
  /** Open the Bookmarks panel. Default false. */
  bookmarks?: boolean;
  /** Open the Review pane (track changes + comments). Default false. */
  reviewPane?: boolean;
  /** Open the Activity panel (online only — who edited & when). Default false. */
  activity?: boolean;
  // ----- chrome -----
  /** Show the ribbon toolbar. Default true (always hidden in readonly). When
   *  false the editor stays fully editable but chromeless — the side drawers it
   *  wires up (outline, bookmarks) still work. */
  toolbar?: boolean;
  /** Start with the ribbon body collapsed (tab strip stays). Default false. */
  ribbonCollapsed?: boolean;
  /** Show the status bar (page/word count + zoom). Default true. */
  statusBar?: boolean;
  /** Show the File ▸ Export **PDF** button. Default true. Set false when the
   *  embedder ships its own export/save pipeline (e.g. via `onSave` or the
   *  `exportPdf()` handle method) and doesn't want the built-in button. */
  exportPdf?: boolean;
  /** Show the File ▸ Export **DOCX** button. Default true. Set false when the
   *  embedder ships its own export/save pipeline (e.g. via `onSave` or the
   *  `exportDocx()` handle method) and doesn't want the built-in button. */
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

/** One other collaborator currently in the document. */
export interface Participant {
  siteId: string;
  user?: UserInfo | undefined;
}

/** Events the WordCanvas wrapper re-emits to the embedder. */
export type WordCanvasEvent =
  | { type: "ready" }
  | { type: "shared"; docId: string; url: string }
  | { type: "userEntered"; siteId: string; user?: UserInfo | undefined }
  | { type: "userLeave"; siteId: string; user?: UserInfo | undefined }
  | { type: "presence"; participants: Participant[] }
  | { type: "modeChanged"; mode: EditMode }
  | { type: "reviewChanged"; review: ReviewLayer }
  | { type: "connectionChanged"; state: ConnectionState; pending: number }
  | { type: "authError"; docId: string | null; status: 401 | 403; message: string }
  | { type: "refused"; docId: string; status: number; message: string; what: "comment" | "reply" | "suggestion" | "other"; text?: string; settled?: Promise<void> }
  | { type: "loadError"; docId: string; status?: number; message: string }
  | { type: "imported"; warnings: ImportWarning[] }
  | { type: "custom"; name: string; payload?: unknown };

/** Handle the editor app exposes back to the WordCanvas wrapper. */
/** What an export does with suggestions: see EditorHandle.exportDocx. */
export type TrackedExport = "reject" | "accept" | "keep";
export interface ExportDocxOptions {
  tracked?: TrackedExport;
}

/** What `exportText` can write. */
export type TextFormat = "txt" | "md" | "html";

/** What a comparison found (see `compareWith`). */
export interface CompareResult {
  changes: CompareChange[];
  /** Both versions in one Word file, where every difference is a tracked change. */
  exportDocx(): Promise<Blob>;
  /** Close the view, if the user hasn't yet. */
  close(): void;
}

export interface EditorHandle {
  getDocument(): Document;
  /** Create a child document sharing this editor's live styles/fonts/theme (see
   *  ChildDocument) — renders or edits a content slice on canvas. */
  createChild(): ChildDocument;
  /** Replace the open document with a programmatically-built one (e.g. from
   *  the DocumentBuilder). The input is cloned; like openDocx, this is a NEW
   *  document — any live collab session is dropped (the next Share forks).
   *  Discards undo history and unsaved edits; preserves zoom + scroll. */
  setDocument(doc: Document): void;
  /** Open a .docx (auto-publishes when online); resolves when loaded. */
  openDocx(file: File | ArrayBuffer): Promise<void>;
  /** Export the current document to a .docx Blob. `tracked` says what becomes of
   *  suggestions: "reject" (the default) gives the original without them, "accept" the text
   *  with all of them, and "keep" writes them and the comments as Word's own tracked changes
   *  and comments, as the toolbar's Export does. For a custom Save button. */
  exportDocx(options?: ExportDocxOptions): Promise<Blob>;
  /** Export the current document to a PDF Blob. */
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
  /** Open the version history beside the document (online, with the toolbar). False if there is none, or if
   *  the user may not see it. */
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
  getMode(): EditMode;
  setMode(mode: EditMode): boolean;
  getReview(): ReviewLayer;
  getKnownUsers(): UserInfo[];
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
  addComment(body: Fragment, mentions?: UserInfo[]): string | null;
  replyToComment(threadId: string, body: Fragment, mentions?: UserInfo[]): void;
  resolveThread(threadId: string, resolved?: boolean): void;
  /** Open the review pane at a comment, and scroll to the text it is about if that is still there. For a
   *  link or a notification: it waits for the document and its comments, and leaves the caret and the
   *  keyboard where they are. With `caret` the caret goes to that text, for a host that calls `focus()`
   *  next. False if there is no such thread, if the user may not see comments, or if the
   *  document can't be opened or its comments don't come within a minute. */
  showComment(threadId: string, options?: { caret?: boolean }): Promise<boolean>;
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

export interface WordCanvasRuntime {
  container: HTMLElement;
  /** Aborted when the instance is destroyed; stops a mount that is not finished. */
  signal?: AbortSignal | undefined;
  /** Backend base URL. Present ⇒ online (sync, publish, share); absent ⇒ offline. */
  backendUrl?: string | undefined;
  /** Supply the token that opens a document, signed by your own backend (see
   *  docs/AUTH.md). Called when a document is opened or shared, and again before the
   *  token expires. The editor only passes it on. Needed when the server runs with
   *  AUTH_MODE=token; without it, `user` is taken on trust. */
  getAuthToken?: GetAuthToken | undefined;
  /** Join an existing collaboration session on load (online only). */
  collabId?: string | undefined;
  /** Caller-supplied identity — stamped on changes/presence (attribution). */
  user?: UserInfo | undefined;
  /** Override how a share link is surfaced; default shows a built-in dialog. */
  onShareLink?: ((url: string, docId: string) => void) | undefined;
  /** Let the editor reflect a share in the page's address bar as `?collab=<id>`
   *  (default true). Set false when your app owns its routes: the editor then never
   *  touches `history`. Build your own link from the `docId` given to `onShareLink`. */
  manageUrl?: boolean | undefined;
  /** When set, the toolbar Export buttons hand the produced file to this hook
   *  instead of triggering a browser download — route it to your own pipeline.
   *  Also makes Ctrl+S / the save-state indicator report a real persistence
   *  target (see `documentTitle`). */
  onSave?: SaveHandler | undefined;
  saveTracked?: TrackedExport | undefined;
  /** Human-readable document name shown in the chrome (top-left of the ribbon).
   *  Falls back to the opened .docx filename, then "Untitled document". Purely
   *  presentational — the model has no title field. */
  documentTitle?: string | undefined;
  /** Mount view-only: hide the editing chrome and make every mutation a no-op
   *  (the document is still selectable, copyable, and live for remote edits). */
  readonly?: boolean | undefined;
  /** Initial editor mode ("edit" | "suggest" | "view"). Defaults to "view" when
   *  `readonly`, else "edit". */
  mode?: EditMode | undefined;
  /** Modes the user may switch to (constrains the picker + setMode). */
  allowedModes?: EditMode[] | undefined;
  /** Users that can be @-mentioned in comments (embedder-supplied roster). */
  knownUsers?: UserInfo[] | undefined;
  /** Draws a person in comments and mentions. */
  avatar?: AvatarRenderer | undefined;
  spellcheck?: SpellcheckOptions | undefined;
  citations?: CitationsOptions | undefined;
  /** Called once the editor is mounted and ready. */
  onReady?: ((handle: EditorHandle) => void) | undefined;
  /** First-load progress sink (JS-chunk download + font fetch). Lets the embedder
   *  drive a loading bar; fires until `phase: "ready"` at `percent: 1`. */
  onLoadProgress?: ((p: LoadProgress) => void) | undefined;
  /** Sink for collaboration events (presence, share, ready) → WordCanvas.on(...). */
  onEvent?: ((ev: WordCanvasEvent) => void) | undefined;
  /** Resolve a custom field's content from the host backend. When set, right-
   *  clicking a custom field offers "Update Field (<name>)", which calls this and
   *  splices the returned OOXML in as the field's new result. */
  resolveField?: FieldResolver | undefined;
  /** Expose the editor to AI agents over WebMCP (navigator.modelContext). `true`
   *  registers all tool buckets; an object restricts/namespaces them. The polyfill
   *  is lazy-loaded only when this is set, so other embedders pay nothing. */
  agentTools?: boolean | AgentToolsOptions | undefined;
  /** Initial view-chrome state (rulers, grid, snap). Omit ⇒ built-in defaults. */
  view?: WordCanvasViewOptions | undefined;
  /** Color theme override (per-instance). Omit ⇒ the built-in look. */
  theme?: EditorTheme | undefined;
  /** Override the LIBRARY's built-in default run/paragraph styles for NEW/blank
   *  documents + the fallback stylesheet. A loaded .docx keeps its own defaults. */
  overrideDefaultStyles?: DefaultStyleOverrides | undefined;
  /** Behavior tuning (zoom step/clamp, indent step, default grid spacing). */
  behavior?: EditorBehavior | undefined;
  /** Develop mode: reveal the "Developer" ribbon tab + Document-tree inspector. */
  develop?: boolean | undefined;
  /** Show the "Organize Pages" reorder-overlay button (Layout tab). Default true. */
  organizePages?: boolean | undefined;
  /** Chrome preset — `'ribbon'` (default) or the quiet `'minimal'` command bar. */
  chrome?: ChromePreset | undefined;
  /** Floating mini-toolbar above a text selection: toggle, or customize its
   *  controls / caret behavior. */
  floatingToolbar?: FloatingToolbarConfig | undefined;
  /** Selecting with a finger, and its menu. */
  touch?: TouchOptions | undefined;
  /** Register custom contextual floating toolbars. */
  contextToolbars?: ContextToolbarSpec[] | undefined;
  /** Custom fonts (URL-loaded faces + sizing) and toolbar disables. */
  fonts?: FontsConfig | undefined;
  /** CJK locale + fallback font tuning. */
  cjk?: CjkConfig | undefined;
  /** Customize the ribbon: reorder/remove built-ins by id and add custom tabs,
   *  groups, and buttons. Called once at mount with a mutation API. */
  customizeRibbon?: CustomizeRibbon | undefined;
  /** Leave whole features out: with `false`, nothing in the editor offers to make one. What a
   *  document already has stays, and can be deleted. All are on by default. `captions` is captions,
   *  their lists, cross-references, equation numbers and heading numbers; `mailMerge` is the
   *  Mailings tab; `compare` is Review ▸ Compare and "Compare with now" of the version history;
   *  `watermark` is Layout ▸ Watermark, which only removes one then.
   *  `citations` has no effect yet. Your own calls, such as `compareWith()`, work
   *  all the same. Change it later with `setFeatures`. */
  features?: FeatureOptions | undefined;
  /** Somebody used one of these features: put in a caption, list, cross-reference, number or
   *  watermark, finished letters, or opened a comparison. Called at most once for each while this editor
   *  lives, and never for undo, an opened file or what others do. */
  onFeatureUsed?: ((feature: Feature) => void) | undefined;
  /** Custom commands + optional keybindings (the command/keymap registry). */
  commands?: EditorCommand[] | undefined;
}
