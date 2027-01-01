// WordCanvas — the embeddable package entry.
//
//   import { WordCanvas } from "@forevka/wordcanvas";
//   const ed = new WordCanvas({ container, backendUrl: "https://…", user });
//   ed.on("userEntered", ({ user }) => showAvatar(user));
//
// `backendUrl` is the online/offline kill-switch: when set, opening a document
// auto-publishes it and exposes a shareable link, edits sync live, and presence
// events fire; when omitted, the editor runs fully offline. Multiple WordCanvas
// instances can coexist on one page (class-scoped chrome, per-instance runtime).

import type { LanguageId, LanguageOptions, SomeTexts } from "./texts/language";
import type { TextKey } from "./texts/en";
import type { Plural } from "./texts/texts";
import type { SpellcheckOptions } from "./spellcheck/spellcheck";
import type { CitationsOptions } from "./ui/citations/host";
import type { AvatarContext, AvatarRenderer } from "./review/avatar";
import type { AgentToolsOptions, CompareResult, EditMode, EditorHandle, ExportDocxOptions, FieldResolver, Participant, SaveEvent, SaveFormat, SaveHandler, TextFormat, TrackedExport, WordCanvasEvent, WordCanvasRuntime, WordCanvasViewOptions } from "./app/runtime";
import type { ChildContent, ChildDocument, ChildEditorHandle, ChildRenderOptions, FieldResolveRequest, FieldResult } from "./index";
import type { CompareChange, Document, Fragment, ReviewLayer, UserInfo } from "@cw/shared";
import type { ChromePreset, CjkConfig, ContextToolbarSpec, CustomFontDef, CustomFontFaces, DefaultStyleOverrides, EditorBehavior, EditorTheme, FloatingToolbarButtonSpec, FloatingToolbarConfig, FloatingToolbarItem, FloatingToolbarOptions, FontsConfig, ToolbarContext, TouchBarOptions, TouchMenuBuiltin, TouchOptions } from "./config";
import { darkCanvasTheme } from "./config";
import type { CustomizeRibbon, RibbonActionContext, RibbonApi, RibbonButtonSpec } from "./ribbon";
import type { CommandContext, EditorCommand } from "./commands";
import type { Feature, FeatureOptions } from "./features";
import type { BadgeDecoration, DecorationSpec, RangeDecoration } from "./decorations";
import type { AuthTokenRequest, GetAuthToken } from "./sync/backend";
import type { ConnectionState } from "./sync/SyncClient";
import type { ImportWarning } from "./import/docx/types";
import { isFileAuthor } from "@cw/shared";
import { registerBlockType } from "./blockRegistry";
import type { CustomBlockType, CustomBlockBox, CustomBlockMeasureCtx, CustomBlockSize } from "./blockRegistry";
import { makeFloatingDialog } from "./ui/floatingDialog";
import type { DocSelection } from "@cw/shared";
import { BUNDLE_SHARE, type LoadProgress } from "./app/loadProgress";

export type { Document, UserInfo, Participant, EditMode, ReviewLayer, Fragment, FieldResolver, FieldResolveRequest, FieldResult, AgentToolsOptions, LoadProgress, WordCanvasViewOptions, SaveEvent, SaveFormat, SaveHandler, CompareResult, CompareChange };
export type { ChildDocument, ChildContent, ChildRenderOptions, ChildEditorHandle };
export type { EditorTheme, DefaultStyleOverrides, EditorBehavior, FontsConfig, CjkConfig, CustomFontDef, CustomFontFaces };
export type { TouchOptions, TouchBarOptions, TouchMenuBuiltin, FloatingToolbarConfig, FloatingToolbarOptions, FloatingToolbarItem, FloatingToolbarButtonSpec };
export type { ContextToolbarSpec, ToolbarContext };
export type { CustomizeRibbon, RibbonApi, RibbonButtonSpec, RibbonActionContext, DocSelection };
export type { EditorCommand, CommandContext };
export type { DecorationSpec, RangeDecoration, BadgeDecoration };
export type { CustomBlockType, CustomBlockBox, CustomBlockMeasureCtx, CustomBlockSize };
export type { SpellcheckOptions };
export type { LanguageId, LanguageOptions, SomeTexts, TextKey, Plural };
export type { AvatarRenderer, AvatarContext };
export type { Feature, FeatureOptions };
export type { AuthTokenRequest, GetAuthToken, ConnectionState };
export { darkCanvasTheme, isFileAuthor, makeFloatingDialog, registerBlockType };

/** The page has one language, that of the editor made last: one that took longer to load doesn't come over it. */
let languagesChosen = 0;
let languageInUse = 0;

export interface WordCanvasOptions {
  /** Element to mount the editor into. */
  container: HTMLElement;
  /** Backend base URL (e.g. "https://api.example.com"). Online iff provided. */
  backendUrl?: string;
  /** Supply the token that opens a document, signed by your own backend (see
   *  docs/AUTH.md). Called when a document is opened or shared, and again before the
   *  token expires. The editor only passes it on. Needed when the server runs with
   *  AUTH_MODE=token; without it, `user` is taken on trust. */
  getAuthToken?: GetAuthToken;
  /** Open this document on load (online only) — e.g. the id returned by an
   *  upload. The canonical name; `collabId` is the deprecated alias. */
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
   *  bytes, the format, and any export warnings — instead of triggering a browser
   *  download. Return a promise to keep the UI responsive while you upload. Omit
   *  to keep the default download behaviour. (For a fully custom button, call
   *  `exportDocx()` / `exportPdf()` on the instance or its EditorHandle.) */
  onSave?: SaveHandler;
  /** What becomes of comments and suggestions in the .docx that `onSave` gets. Default
   *  `"reject"`: a clean file without them, as before 0.13. With `"keep"` they are in it as
   *  Word's own comments and tracked changes, and come back when the file is opened again. Use
   *  it when the file is where your app keeps the document. (A download from the toolbar
   *  always keeps them.) */
  saveTracked?: TrackedExport;
  /** Human-readable document name shown in the chrome (top-left of the ribbon,
   *  next to the live save-state indicator). Falls back to the opened .docx
   *  filename, then "Untitled document". Downloads are named after it. Change it later
   *  with `setDocumentTitle`. */
  documentTitle?: string;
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
  /** Citing sources: find them by a DOI or a title (`lookup`), take them from a library that
   *  you keep for the user (`library`), and which styles there are. All of it is optional; the
   *  editor itself makes no requests. */
  citations?: CitationsOptions;
  /** Resolve a custom (developer-defined) field's content from your backend. When
   *  provided, right-clicking a custom field in the document offers "Update Field
   *  (<name>)"; this callback receives the field's name + verbatim instruction and
   *  must return OOXML (w:p / w:tbl, or a full w:document) for its new result. */
  resolveField?: FieldResolver;
  /** Expose this editor to AI agents over [WebMCP](https://webmcp.dev)
   *  (the standard `navigator.modelContext` API). `true` registers the full tool
   *  set (read & inspect — including a layout-geometry dump for debugging render
   *  issues — plus suggestions, comments, and direct edits); pass an object to
   *  restrict capabilities or namespace tool names. The WebMCP polyfill is
   *  lazy-loaded only when this is set, so it adds nothing for embedders that
   *  don't opt in. Connect an agent via the WebMCP browser extension / Chrome
   *  DevTools MCP. */
  agentTools?: boolean | AgentToolsOptions;
  /** Initial view-chrome state — full control over what the reader sees on open:
   *  the horizontal & vertical rulers, drawing grid + snap + step, the Outline /
   *  Bookmarks / Review / Activity panels, the ribbon toolbar (and whether it
   *  starts collapsed), the status bar, and the initial zoom. Omit any field to
   *  keep its default. */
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
  /** Chrome preset (critique Move 1): `'ribbon'` (default) is the classic Word-style
   *  tabbed ribbon; `'minimal'` demotes it to a quiet ~44px command bar (title + save
   *  state, undo/redo, style picker, six core formatting commands, an insert `＋`, and
   *  an overflow that opens the command palette), routing everything else through the
   *  contextual bar, the Inspector and the command palette. */
  chrome?: ChromePreset;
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
  /** Supply your OWN fonts, loaded from URLs at runtime. Each custom font needs a
   *  `family` (stored in the model + shown in the toolbar), per-style face URLs
   *  (`regular` required; bold/italic/boldItalic optional, falling back to regular),
   *  and REQUIRED `sizing` ({ ascent, descent } as fractions of em) so the editor
   *  and the PDF/DOCX exporters paginate identically. `disableBuiltin` hides
   *  built-in families (by their original name, e.g. "Calibri") from the toolbar
   *  only — they stay loaded so a loaded .docx that uses them still renders.
   *  TTF/OTF only (WOFF2 is not supported). Font hosts must allow CORS. */
  fonts?: FontsConfig;
  /** CJK (Chinese/Japanese/Korean) tuning. Line-breaking and kinsoku work without
   *  config; set `cjk.locale` ("ja"/"ko"/"zh") to tune locale-specific breaking,
   *  and `cjk.fallbackFont` to a registered `fonts` family so CJK glyphs measure,
   *  export, and embed with a known font instead of an arbitrary system one. */
  cjk?: CjkConfig;
  /** Customize the ribbon toolbar. Called once at mount with a `RibbonApi` to
   *  reorder/remove built-in tabs/groups/buttons (by id — discover them with
   *  `api.tabs()/groups()/items()`) and add your own tabs, groups, and buttons.
   *  A custom button's `onClick` receives a `RibbonActionContext` (the editor
   *  handle + `getSelection`/`insertText`/`emit`/`registerCleanup`) — for macros,
   *  config popups, and informational popups. */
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
  /** Register custom commands and (optionally) bind keyboard shortcuts to them —
   *  the additive, fork-free way to add editor behavior. Each command's `run`
   *  receives the same `CommandContext` (== `RibbonActionContext`) a custom
   *  ribbon button gets, so a macro is interchangeable between a keystroke, a
   *  button, and `handle.runCommand(id)`. Bindings use "Mod+Shift+K" syntax
   *  (`Mod` = Ctrl on Windows/Linux, Cmd on macOS); the built-in editing chords
   *  (Ctrl+B/I/U/Z/Y, Ctrl+Enter) always take precedence. */
  commands?: EditorCommand[];
  /** Track first-load progress so you can show a loader while the big chunks
   *  stream. Fires for the editor JS chunk download (`phase: "bundle"`,
   *  indeterminate) and the bundled font fetch (`phase: "fonts"`, the dominant
   *  ~9 MB cost — counted file by file), then once at `phase: "ready"`
   *  with `percent: 1`. Read `percent` (0..1, monotonic) to drive a progress bar. */
  onLoadProgress?: (progress: LoadProgress) => void;
}

/** Event name → payload, for `on(...)`. */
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

type Handler<E extends keyof WordCanvasEventMap> = (data: WordCanvasEventMap[E]) => void;

export class WordCanvas {
  private handle: EditorHandle | null = null;
  private readonly life = new AbortController();
  private readonly ready: Promise<EditorHandle>;
  /** Resolves when `ready` never will, or no longer matters. */
  private readonly over: Promise<void>;
  private readonly handlers = new Map<string, Set<(data: unknown) => void>>();

  constructor(opts: WordCanvasOptions) {
    let end!: () => void;
    this.over = new Promise((resolve) => (end = resolve));
    this.life.signal.addEventListener("abort", () => end());
    this.ready = new Promise<EditorHandle>((resolve) => {
      const runtime: WordCanvasRuntime = {
        container: opts.container,
        signal: this.life.signal,
        backendUrl: opts.backendUrl,
        getAuthToken: opts.getAuthToken,
        // `docId` is the canonical name; fall back to the deprecated `collabId`.
        collabId: opts.docId ?? opts.collabId,
        user: opts.user,
        onShareLink: opts.onShareLink,
        manageUrl: opts.manageUrl,
        onSave: opts.onSave,
        saveTracked: opts.saveTracked,
        documentTitle: opts.documentTitle,
        readonly: opts.readonly,
        mode: opts.mode,
        allowedModes: opts.allowedModes,
        knownUsers: opts.knownUsers,
        avatar: opts.avatar,
        spellcheck: opts.spellcheck,
        citations: opts.citations,
        resolveField: opts.resolveField,
        agentTools: opts.agentTools,
        view: opts.view,
        theme: opts.theme,
        overrideDefaultStyles: opts.overrideDefaultStyles,
        behavior: opts.behavior,
        develop: opts.develop,
        organizePages: opts.organizePages,
        chrome: opts.chrome,
        floatingToolbar: opts.floatingToolbar,
        touch: opts.touch,
        contextToolbars: opts.contextToolbars,
        fonts: opts.fonts,
        cjk: opts.cjk,
        customizeRibbon: opts.customizeRibbon,
        features: opts.features,
        onFeatureUsed: opts.onFeatureUsed,
        commands: opts.commands,
        onLoadProgress: opts.onLoadProgress,
        onReady: (h) => {
          this.handle = h;
          resolve(h);
        },
        onEvent: (ev) => this.emit(ev),
      };
      // Lazy-load the editor chunk, then mount this instance. Each call mounts an
      // independent editor (the chunk's module-eval cost is shared, the mount is
      // per-instance), so multiple WordCanvas instances coexist on one page.
      // Bracket the chunk download for the loading bar: a dynamic import() can't
      // be byte-measured, so report 0 here and snap to BUNDLE_SHARE on resolve;
      // mountEditorApp then drives the measurable fonts → ready progress.
      opts.onLoadProgress?.({ phase: "bundle", percent: 0, loaded: 0, total: 0 });
      const choice = ++languagesChosen;
      const speaks = opts.language && import("./texts/language").then((m) => m.loadLanguage(opts.language!)).catch((e: unknown) => {
        console.warn("[wordcanvas] language: it couldn't be loaded.", e);
        return undefined;
      });
      void Promise.all([import("./editorApp"), speaks]).then(([m, speak]) => {
        if (this.life.signal.aborted) return;
        if (speak && choice > languageInUse) {
          languageInUse = choice;
          speak();
        }
        opts.onLoadProgress?.({ phase: "bundle", percent: BUNDLE_SHARE, loaded: 0, total: 0 });
        return m.mountEditorApp(runtime);
      }).catch((e: unknown) => {
        end();
        throw e; // still the page's to report
      });
    });
  }

  /** Subscribe to a collaboration event. Returns an unsubscribe function. */
  on<E extends keyof WordCanvasEventMap>(event: E, handler: Handler<E>): () => void {
    let set = this.handlers.get(event);
    if (!set) this.handlers.set(event, (set = new Set()));
    set.add(handler as (data: unknown) => void);
    return () => this.off(event, handler);
  }

  /** Unsubscribe a handler previously passed to on(). */
  off<E extends keyof WordCanvasEventMap>(event: E, handler: Handler<E>): void {
    this.handlers.get(event)?.delete(handler as (data: unknown) => void);
  }

  private emit(ev: WordCanvasEvent): void {
    const { type, ...data } = ev;
    for (const h of this.handlers.get(type) ?? []) h(data as unknown);
  }

  /** Resolves once the editor is mounted and ready. */
  whenReady(): Promise<EditorHandle> {
    return this.ready;
  }

  /** Create a child document that shares this editor's live styles, fonts and
   *  theme. Use it to render a real, document-styled preview of a content slice
   *  (e.g. a style sample, a field result, or any blocks/fragment/OOXML) onto a
   *  canvas — instead of an HTML approximation — or to mount a canvas-native
   *  editor over a slice. Returned synchronously; render() calls before the editor
   *  is ready are buffered and flush on ready. (mountEditor() requires the editor
   *  to be ready — await whenReady() first.) */
  createChild(): ChildDocument {
    let real: ChildDocument | null = null;
    let pendingRender: (() => void) | null = null;
    let destroyed = false;
    void this.ready.then((h) => {
      if (destroyed) return;
      real = h.createChild();
      pendingRender?.();
      pendingRender = null;
    });
    return {
      render: (target: HTMLElement, content: ChildContent, opts?: ChildRenderOptions): void => {
        const op = (): void => real?.render(target, content, opts);
        if (real) op();
        else pendingRender = op; // keep only the latest pre-ready render
      },
      mountEditor: (target: HTMLElement, content: ChildContent, opts?: ChildRenderOptions): ChildEditorHandle => {
        if (!real) throw new Error("WordCanvas.createChild(): await whenReady() before mountEditor()");
        return real.mountEditor(target, content, opts);
      },
      destroy: (): void => {
        destroyed = true;
        real?.destroy();
        real = null;
      },
    };
  }

  /** Open a .docx. When online, auto-publishes it and surfaces a share link. */
  async openDocx(file: File | ArrayBuffer): Promise<void> {
    return (await this.ready).openDocx(file);
  }

  /** Export the current document to a .docx Blob. `tracked` says what becomes of
   *  suggestions: "reject" (the default) gives the original without them, "accept" the text
   *  with all of them, and "keep" writes them and the comments as Word's own tracked changes
   *  and comments, as the toolbar's Export does. Wire it to your own Save button and POST it
   *  anywhere. Resolves once the editor is ready. */
  async exportDocx(options?: ExportDocxOptions): Promise<Blob> {
    return (await this.ready).exportDocx(options);
  }

  /** Export the current document to a PDF Blob (see `exportDocx`). */
  async exportPdf(): Promise<Blob> {
    return (await this.ready).exportPdf();
  }

  /** Export the current document as plain text ("txt"), Markdown ("md") or one web page with
   *  its styles and pictures in it ("html"), without suggestions. Markdown leaves pictures
   *  out but for their description. */
  async exportText(format: TextFormat): Promise<Blob> {
    return (await this.ready).exportText(format);
  }

  /** Open the browser's print dialog on the PDF. In Firefox and Safari the PDF opens in a new
   *  tab instead, so call it from a click. */
  print(): Promise<void> {
    // Not after another await when the editor is there: opening a tab must follow the click.
    return this.handle ? this.handle.print() : this.ready.then((h) => h.print());
  }

  /** Show what is different in another document, or a Word file, over the editor: this one is
   *  the older version, the other the newer. The document stays as it is; suggestions in either
   *  count as accepted. Resolves when the result is shown. */
  async compareWith(other: Document | ArrayBuffer | File): Promise<CompareResult> {
    return (await this.ready).compareWith(other);
  }

  /** Open the version history beside the document (online, with the toolbar), for a menu of your own.
   *  Resolves to false if there is none, or if the user may not see it. */
  async showHistory(): Promise<boolean> {
    return (await this.ready).showHistory();
  }

  /** Replace the open document with a programmatically-built one (e.g. a
   *  DocumentBuilder result). The input is cloned. Like openDocx, this starts
   *  a NEW document: undo history and any live collab session are dropped
   *  (the next share() forks). Zoom and scroll position are preserved, so
   *  calling this on every data change gives a stable live preview. */
  async setDocument(doc: Document): Promise<void> {
    (await this.ready).setDocument(doc);
  }

  /** Publish the current document and resolve its shareable link (online only). */
  async share(): Promise<string> {
    return (await this.ready).share();
  }

  // ---- review layer (track changes + comments) ----------------------------

  /** Current editor mode. Returns null before the editor is ready. */
  getMode(): EditMode | null {
    return this.handle?.getMode() ?? null;
  }

  /** Switch mode. Resolves to false if the mode isn't allowed (or not ready). */
  async setMode(mode: EditMode): Promise<boolean> {
    return (await this.ready).setMode(mode);
  }

  /** Snapshot of the review overlay (suggestions + comment threads). */
  async getReview(): Promise<ReviewLayer> {
    return (await this.ready).getReview();
  }

  /** The effective @-mentionable roster: the configured base PLUS whoever is
   *  live-editing the document right now (auto-merged from presence). */
  async getKnownUsers(): Promise<UserInfo[]> {
    return (await this.ready).getKnownUsers();
  }

  /** Replace the configured base roster (live editors are still merged on top). */
  async setKnownUsers(users: UserInfo[]): Promise<void> {
    (await this.ready).setKnownUsers(users);
  }

  /** The document has another name now. The next downloads get it. */
  async setDocumentTitle(title: string): Promise<void> {
    (await this.ready).setDocumentTitle(title);
  }

  /** Turn spellcheck on with another source, or off with null. */
  async setSpellcheck(spellcheck: SpellcheckOptions | null): Promise<void> {
    (await this.ready).setSpellcheck(spellcheck);
  }

  /** Leave other features out. Replaces what `features` or the last call said. */
  async setFeatures(features: FeatureOptions): Promise<void> {
    (await this.ready).setFeatures(features);
  }

  async acceptSuggestion(id: string): Promise<void> {
    (await this.ready).acceptSuggestion(id);
  }
  async rejectSuggestion(id: string): Promise<void> {
    (await this.ready).rejectSuggestion(id);
  }
  async acceptAllSuggestions(): Promise<void> {
    (await this.ready).acceptAllSuggestions();
  }
  async rejectAllSuggestions(): Promise<void> {
    (await this.ready).rejectAllSuggestions();
  }

  /** Add a comment thread anchored to the current selection (a rich-text body;
   *  `mentions` are @-tagged users). Resolves to the thread id, or null if
   *  there's no selection. */
  async addComment(body: Fragment, mentions?: UserInfo[]): Promise<string | null> {
    return (await this.ready).addComment(body, mentions);
  }
  async replyToComment(threadId: string, body: Fragment, mentions?: UserInfo[]): Promise<void> {
    (await this.ready).replyToComment(threadId, body, mentions);
  }
  async resolveThread(threadId: string, resolved = true): Promise<void> {
    (await this.ready).resolveThread(threadId, resolved);
  }
  /** Open the review pane at a comment, and scroll to the text it is about if that is still there. For a
   *  link or a notification: it waits for the document and its comments, and leaves the caret and the
   *  keyboard where they are. With `caret` the caret goes to that text, for a host that calls `focus()`
   *  next. False if there is no such thread, if the user may not see comments, or if the
   *  document can't be opened or its comments don't come within a minute. */
  async showComment(threadId: string, options?: { caret?: boolean }): Promise<boolean> {
    return (await Promise.race([this.ready, this.over]))?.showComment(threadId, options) ?? false;
  }

  /** Current selection/caret. Returns null before the editor is ready or when
   *  the editor isn't focused. */
  getSelection(): DocSelection | null {
    return this.handle?.getSelection() ?? null;
  }

  /** Put the keyboard into the text: at the caret, or at the start if there is none yet. */
  async focus(): Promise<void> {
    (await this.ready).focus();
  }

  /** Insert plain text at the caret (replacing any selection). */
  async insertText(text: string): Promise<void> {
    (await this.ready).insertText(text);
  }

  getDocId(): string | null {
    return this.handle?.getDocId() ?? null;
  }

  getShareLink(): string | null {
    return this.handle?.getShareLink() ?? null;
  }

  /** Unmount and release everything the editor added to the page. Safe to call at
   *  any time, including before `whenReady()` resolves (which it then never does). */
  destroy(): void {
    this.life.abort(); // stops a mount that is still under way
    this.handle?.destroy();
    this.handle = null;
    this.handlers.clear();
  }
}
