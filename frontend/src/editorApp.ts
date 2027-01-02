import { inShared, personName } from "./texts/inShared";
import { bakeReview, colorForId, configureIds, deserializeDocument, forEachReviewImage, freshId, isContentsEntry, isFileAuthor, reconstruct, serializeDocument, DEFAULT_CHAR_STYLE, DOCX_MIME, PDF_MIME, PX_PER_INCH, ptToPx as sharedPtToPx, pxToPt as sharedPxToPt, countableParts, countDocument, countParagraph, countRuns, resolveReferences, sliceRuns, soundDocument, toShownOffset, userDisplayName, type Change, type CountOptions, type DocSelection, type Document, type Fragment, type ParaStyle, type Op, type ReviewLayer, type ReviewOp, type TextCounts, WS_CLOSE } from "@cw/shared";
import { resolveConfig, type ChromePreset } from "./config";
import { emptyParagraphFor } from "./builder/blockFactory";
import { isHuge } from "./media/imageSize";
import { mediaIdsOf, mediaStore, mediaUrl, pruneOrphanMedia, registerMediaBytes, registerMediaRetention, rehydrateDocMedia } from "./media/store";
import { AuthError, Backend, BackendError } from "./sync/backend";
import type { Activity, HistoryList } from "./ui/historyList";
import { createVersionHistory } from "./ui/versionHistory";
import { createFeatures, type Feature } from "./features";
import { lazyDialog, loadDialogsAhead } from "./ui/lazyDialog";
import { offersCopy, onlineBadge } from "./sync/onlineBadge";
import { inEnglish, say, type Label } from "./texts/en/app";
import { say as saySaving } from "./texts/en/saving";
import { chosenLocale, formatNumber, hasOwnTexts, inTime, markLanguage, textLocale } from "./texts/texts";
import { SyncClient } from "./sync/SyncClient";
import { createEditor, type CurrentFormat, type Editor, type EditMode, type InspectorProbe, type SearchState } from "./index";
import type { Command } from "./editor/state";
import type { CommentDraft } from "./editor/commentController";
import type { ShapeDash } from "@cw/shared";
import { createLayoutEngine } from "./layout/engine";
import { stressDoc } from "./model/stressDoc";
import { importDocx, type ImportResult, type ImportPhase } from "./import/docx/importDocx";
import { exportDocument, type ExportFormat, type ExportWarning } from "./export/exportDocument";
import { loadArabicFallbackFont, loadCjkFallbackFont, watchForMoreCjk, dropPendingCjk, loadHebrewFallbackFont, loadEditorFonts } from "./export/shared/editorFonts";
import { ARABIC_FONT_FAMILY, CJK_FONT_FAMILY, HEBREW_FONT_FAMILY } from "./fonts/clones";
import { fontsProgress } from "./app/loadProgress";
import { uuid } from "./app/uuid";
import { firstFamilyToken, toolbarFonts } from "./fonts/clones";
import { createFontRegistry, normalizeFamily } from "./fonts/customRegistry";
import { forgetWidths } from "./layout/prepareCache";
import type { CompareResult, EditorHandle, Participant, TextFormat, TrackedExport, WordCanvasRuntime } from "./app/runtime";
import { buildShell } from "./app/shell";
import { colourName } from "./ui/colourName";
import { endOfFixed, scrollAlong, seenOfWindow, zeroOfFixed } from "./paint/intoView";
import { putAbove, zeroOf } from "./ui/aboveHost";
import { isFingerFirst, isShownByUs, placeForList, touchLayoutOf } from "./ui/touchLayout";
import type { TouchBar } from "./ui/touchBar";
import { ensureWordCanvasStyles } from "./ui/styles";
import { pressedByKey, showContextMenu, type MenuEntry } from "./ui/contextMenu";
import { columnsMenu, pageNumberMenu, sectionBreakMenu, watermarkMenu } from "./ui/layoutMenus";
import { caretRect, columnAt } from "./layout/geometry";
import { createFloatingFormatBar } from "./ui/floatingFormatBar";
import { createContextToolbarManager } from "./ui/contextToolbar";
import { createSurfaceManager, type SurfaceHandle } from "./ui/surfaceManager";
import { showInputDialog } from "./ui/inputDialog";
import type { SettingsGroup } from "./ui/settingsDialog";
import { linkFromField } from "./editor/links";
import { formatUnit, lengthUnit, setLengthUnit, unitToPx, type LengthUnit } from "./ui/units";
import { dateExample, dateForms, ownLocale } from "./ui/dateForms";
import { readPref, writePref } from "./ui/prefs";
import { isOnByDefault, type AutoformatRule } from "./editor/autoformat";
import { languagesOf, proofingOf, setProofing, type Ranges } from "./editor/proofing";
import type { PaletteCommand } from "./ui/commandPalette";
import { keepPullsInside } from "./input/pull";
import { createImageContextToolbar } from "./ui/imageContextToolbar";
import { createShapeContextToolbar } from "./ui/shapeContextToolbar";
import { createLinkContextToolbar } from "./ui/linkContextToolbar";
import { createTableContextToolbar } from "./ui/tableContextToolbar";
import { createEquationContextToolbar } from "./ui/equationContextToolbar";
import { createReviewContextToolbar } from "./ui/reviewContextToolbar";
import { createCitationContextToolbar } from "./ui/citationContextToolbar";
import { styleOf, stylesFor } from "./ui/citations/host";
import { removeCitationCmd, setBibliographyCmd, setCitationOrderCmd, setCitationStyleCmd } from "./editor/citations";
import type { CitationStyleId } from "@cw/shared";
import { createNoteContextToolbar } from "./ui/noteContextToolbar";
import { createTocContextToolbar } from "./ui/tocContextToolbar";
import { createListContextToolbar } from "./ui/listContextToolbar";
import { createInsertMenuToolbar } from "./ui/insertMenuToolbar";
import { createCustomContextToolbar } from "./ui/customContextToolbar";
import type { FloatingToolbarButtonSpec, ToolbarContext } from "./config";
import type { StyleManagerHandle } from "./ui/styleManager";
import type { DevPanelHandle } from "./ui/devPanel";
import type { PageLayoutHandle } from "./ui/pageLayout";
import type { ShapeSizePositionHandle } from "./ui/shapeSizePosition";
import type { OrganizePagesHandle } from "./ui/organizePages";
import type { ParagraphDialogHandle } from "./ui/paragraphDialog";
// The equation editor pulls in the whole LaTeX toolchain (parser + serializer +
// symbol tables, several hundred KB of source) and the symbol picker — both are
// click-driven dialogs, so they load lazily (same pattern as the WebMCP polyfill
// and agent chat) and stay out of the initial editor chunk. Types are erased at
// runtime, so the type-only import below costs nothing.
import type { SymbolPickerHandle } from "./ui/symbolPicker";
import { downloadMedia, fetchChanges, loadCollabDocument, loadCollabReview, localiseOps, mediaIdsInOps, portableOps, postLarge, publishDocument, uploadMedia, type DocumentRights, type DocumentRole } from "./sync/collab";
import { avatarOf } from "./review/avatar";
import { attachMentionAutocomplete } from "./review/mentions";
import { struckIn, unstruck } from "./review/struck";
import { showBusy } from "./app/busyOverlay";
import { forgetPrinted, printPdf } from "./app/printPdf";
import { noticesOf, raiseNotices } from "./app/notice";
import { downloadBlob } from "./app/download";
import { pageOfBlockMap } from "./recalc/recalcToc";
import { tokensOn } from "./layout/tokens";
import type { Version } from "./compare/openComparison";
import type { Mailings } from "./mailMerge/mailings";
import { emitBuilderCode } from "./codegen/emit";
// Ribbon/toolbar command set + style helpers + icons — the chrome, not the core.
// (Hoisted here from the toolbar block; ES imports must be top-level, and the
// toolbar code now lives inside mountEditorApp.)
import { anchorBeforeId, type RibbonActionContext, type RibbonApi, type RibbonButtonSpec } from "./ribbon";
import { chordMatches, isMac, keyMatches, resolveCommandBindings, type EditorCommand } from "./commands";
import {
  insertText as insertTextCmd,
  setCustomBlockData as setCustomBlockDataCmd,
  insertImage,
  insertImageInCell,
  caretBehindObject,
  replaceImage,
  setShapeProps,
  bringShapeToFront,
  sendShapeToBack,
  setShapeLayer,
  insertEquation,
  insertInlineEquation,
  insertSymbolCmd,
  insertText,
  insertFieldCmd,
  insertTable,
  insertTableRowCmd,
  insertTableColumnCmd,
  deleteTableRowCmd,
  deleteTableColumnCmd,
  deleteTableCmd,
  mergeCellsCmd,
  unmergeCellCmd,
  setTableWidthModeAtSelectionCmd,
  setTablePreferredWidthAtSelectionCmd,
  setTableAlignAtSelectionCmd,
  setCellVAlignCmd,
  setCellTextDirectionCmd,
  setRowHeightAtSelectionCmd,
  setRowPropsCmd,
  setTablePropsAtSelectionCmd,
  tableAtSelection,
  setImageProps,
  applyNamedStyle,
  applyCharStyle,
  updateStyleToSelection,
  renameNamedStyle,
  restoreParagraphsCmd,
  styleInstanceRanges,
  hasDirectFormattingAt,
  type ParaSnapshot,
  setParaProps,
  addBookmarkCmd,
  removeBookmarkCmd,
  renameBookmarkCmd,
  toggleList,
  changeListLevel,
  setEquationAlignCmd,
  applyListStyleCmd,
  toggleMultilevelList,
  toggleHighlight,
  toggleVerticalAlign,
  setDirection,
  changeCaseCmd,
  adjustIndentCmd,
  clearCharFormatting,
  type CaseMode,
  setLinkCmd,
  insertLink,
  insertPageBreak,
  insertTocCmd,
  setWordGoal,
  reorderPageGroupCmd,
  insertFootnoteCmd,
  insertEndnoteCmd,
  deleteNoteCmd,
  insertContentControl,
  wrapImageInContentControl,
  removeContentControl,
  applyPageSetup,
  pageSetupAt,
} from "./editor/commands";
import { setHeadingNumberingCmd, updateCaptionListCmd } from "./editor/referenceCommands";
import { outdatedIn, updateOutdatedCmd } from "./editor/outdated";
import { headingNumberingOf, isHiddenBookmark, listMarkers, shownSuggestions, suggestionCards, struckText } from "@cw/shared";
import { defaultStylesheet, styleById, styleType, WORD_COMPAT } from "@cw/shared";
import { styleTitle } from "./texts/styleTitle";
import { bulletListDefinition, defaultListDefinition, numberListDefinition, paragraphsOf, textOfRuns } from "@cw/shared";
import { blockById, containerListOf, containerOf, locateParagraph, withTableLines } from "@cw/shared";
import { isUkrainian } from "@cw/shared";
import type { RowProps, TableBlock, TableCell } from "@cw/shared";
import { ICONS } from "./ui/icons";
import { readRecent, pushRecent } from "./ui/recentList";

// Large dialogs that are opened now and then.
const withStyleManager = lazyDialog(() => import("./ui/styleManager"));
const withPageLayout = lazyDialog(() => import("./ui/pageLayout"));
const withWatermarkDialog = lazyDialog(() => import("./ui/watermarkDialog"));
const withOutdatedDialog = lazyDialog(() => import("./ui/outdatedDialog"), true);
const withOrganizePages = lazyDialog(() => import("./ui/organizePages"));
const withDevPanel = lazyDialog(() => import("./ui/devPanel"));
// Small ones that are asked for from the keyboard or a menu; fetched when the browser is idle.
const withFontDialog = lazyDialog(() => import("./ui/fontDialog"), true);
const withParagraphDialog = lazyDialog(() => import("./ui/paragraphDialog"), true);
const withSettingsDialog = lazyDialog(() => import("./ui/settingsDialog"), true);
const withShortcutsCheatsheet = lazyDialog(() => import("./ui/shortcutsCheatsheet"), true);
const withCommandPalette = lazyDialog(() => import("./ui/commandPalette"), true);
const withShapeSizePosition = lazyDialog(() => import("./ui/shapeSizePosition"), true);

// Dev hook for in-browser verification (break-rule scans, perf probes, and the
// snapshot/replay round-trip). Assigned near the end of mountEditorApp.
declare global {
  interface Window {
    __cw?: unknown;
  }
}

// Ruler tick GEOMETRY shared by the horizontal ruler (draw) and the vertical
// ruler (drawV), kept here so the two stay pixel-identical. Colors + font are
// per-instance (config.theme.ruler).
const RULER_TICK_START = 4; // band edge the ticks hang from
const RULER_TICK_LEN = 10; // major (inch) tick extent
const RULER_HALF_TICK_LEN = 8; // half-inch tick extent

// Mount ONE editor into runtime.container and hand its control surface to
// runtime.onReady. Called once per WordCanvas instance — every binding below is
// per-call, so multiple editors coexist on a single page. The CSS is class-based
// (see ui/styles.ts) and all off-container artifacts are tracked for destroy().
export async function mountEditorApp(runtime: WordCanvasRuntime): Promise<void> {
  // Resolve config FIRST: custom fonts must be registered (so cloneFamilyFor /
  // metrics know them) and loaded before the first layout. pretext measures with the
  // same font strings the paint layer draws with, so a late font swap would desync
  // them. The editor renders the bundled metric clones (Calibri→Carlito, …) plus any
  // custom fonts, so layout matches the PDF/DOCX exporters exactly.
  const config = resolveConfig({
    ...(runtime.theme ? { theme: runtime.theme } : {}),
    ...(runtime.overrideDefaultStyles ? { overrideDefaultStyles: runtime.overrideDefaultStyles } : {}),
    ...(runtime.behavior ? { behavior: runtime.behavior } : {}),
    ...(runtime.fonts ? { fonts: runtime.fonts } : {}),
    ...(runtime.cjk ? { cjk: runtime.cjk } : {}),
    ...(runtime.develop !== undefined ? { develop: runtime.develop } : {}),
    ...(runtime.organizePages !== undefined ? { organizePages: runtime.organizePages } : {}),
    ...(runtime.chrome !== undefined ? { chrome: runtime.chrome } : {}),
    ...(runtime.floatingToolbar !== undefined ? { floatingToolbar: runtime.floatingToolbar } : {}),
    ...(runtime.contextToolbars !== undefined ? { contextToolbars: runtime.contextToolbars } : {}),
  });
  // This editor instance's own font registry — threaded into its layout engine and
  // paint layer (below) so its custom fonts can't be clobbered by another WordCanvas
  // instance on the page, and into its exports via config.fonts.
  const fontRegistry = createFontRegistry();
  const loadedFamilies = await loadEditorFonts(
    (loaded, total) => runtime.onLoadProgress?.(fontsProgress(loaded, total)),
    config.fonts,
  );
  // Register only families whose required Regular face actually loaded, so a custom
  // font that failed (CORS/404) falls back to a clone consistently in the editor —
  // the same fallback the exporter makes when its own fetch fails. (Layout reads
  // the registry below, so registration must happen before the first engine.layout.)
  fontRegistry.register({ fonts: config.fonts.fonts.filter((f) => loadedFamilies.has(normalizeFamily(f.family))) });
  await document.fonts.ready;
  if (runtime.signal?.aborted) return; // destroyed meanwhile; nothing is on the page yet
  // CJK fallback + locale are passed to this instance's layout engine (below), which
  // re-asserts them at the top of every layout pass — no process-global juggling.

  // Give this editor session a unique siteId so every block/cell id it mints is
  // disjoint from other collaborating clients' ids (see shared/ids). A short
  // random token is enough; the server later assigns the authoritative ordering.
  configureIds(uuid().slice(0, 8));

  ensureWordCanvasStyles();
  const shell = buildShell(runtime.container);
  const app = shell.app;

  // Config was resolved at the top of mountEditorApp (fonts must register before the
  // first layout). Everything below reads from `config`; omitting an option keeps the
  // built-in look. Theme + behavior thread into the editor via editorOpts; the
  // typography override seeds new/blank docs (a loaded .docx keeps its own).
  // Recolor the gray gutter behind the pages + the ruler troughs (inline overrides
  // the static .cw-app/.cw-ruler stylesheet rules, so it stays per-instance).
  app.style.background = config.theme.canvasBackground;
  shell.ruler.style.background = config.theme.canvasBackground;
  shell.vruler.style.background = config.theme.canvasBackground;

  // Per-instance teardown. Global window/document listeners are registered with
  // this signal, and body-level floating panels (popovers, find bar, image bar,
  // page-setup, the colour <input>) are tracked in `detachables` — destroy()
  // aborts the signal and removes them, so nothing leaks outside shell.root.
  const teardown = new AbortController();
  const showNotice = noticesOf(teardown.signal);
  keepPullsInside(shell.root, app, teardown.signal);
  // This instance's dialogs/overlays and its Escape handling (never shared with
  // another editor on the page). Also decides which editor owns a page-level key.
  const surfaces = createSurfaceManager(shell.root, () => touchBar?.isInTheWay() || editor.focus());
  // destroy() can come while a document is still loading (the host's token endpoint
  // may take a while). There is no handle yet, so clean up what exists so far.
  let loading: ReturnType<typeof showBusy> | null = null;
  let mounted = false;
  runtime.signal?.addEventListener(
    "abort",
    () => {
      if (mounted) return; // the handle's destroy() does it
      teardown.abort();
      surfaces.dispose();
      loading?.done();
      shell.root.remove();
    },
    { once: true },
  );
  const detachables: Element[] = [];
  // Container-width compact ribbon observer (assigned in the ribbon block below).
  let compactRO: ResizeObserver | null = null;
  // Recomputes width-driven chrome state (compact ribbon, outline auto-collapse, tab
  // overflow). Assigned in the ResizeObserver block below; hoisted so applyChrome can
  // re-run it after a runtime preset swap changes the toolbar layout. No-op until then.
  let applyResponsive: (w: number) => void = () => {};
  // Responsive layout state (row 12 / critique R1-R4). autoFit = keep the page
  // fit-to-width until the user manually zooms; the outline auto-collapse below
  // narrow widths is remembered so it reopens when there's room again.
  let autoFit = false;
  let applyingFit = false; // true only while WE call setZoom, so onZoomChange can tell manual zoom apart
  /** Fits the page of another document, on a phone or a tablet. */
  let fitAgain: () => void = () => {};
  let autoCollapsedOutline = false;
  let setOutlineOpen: (v: boolean) => void = () => {};
  let isOutlineOpen: () => boolean = () => false;
  // Navigator (row 17): the bookmarks block renders its list into this panel, and
  // toggleBookmarks switches the rail to the Marks tab, once the rail is built.
  let navMarksPanel: HTMLElement | null = null;
  let navShow: (tab: string) => void = () => {};

  // Dark-mode chrome (critique V2) + the user Theme preference (File ▸ Settings,
  // FIX 2). :root[data-theme] drives the dark stylesheet. Precedence:
  //   explicit user choice (Light/Dark)  >  host-pinned data-theme  >  default.
  //
  // DARK IS NOT OFFERED TO END USERS YET — it needs polish. While THEME_UI_READY is
  // false the Theme picker is hidden AND the default is Light (not "follow the OS"),
  // so a dark-OS machine no longer gets an unpolished dark editor out of the box. All
  // dark-theme CSS stays live (it is keyed on data-theme="dark", which we simply don't
  // set), and a host can still pin data-theme="dark" deliberately. Flip this one flag
  // to true to re-enable the Light/Dark/Match-system picker and OS-follow once dark is
  // ready. Every dark rule — chrome AND the floating context bars — keys on
  // data-theme="dark", so this flag is the single control point.
  const THEME_UI_READY = false;
  type ThemePref = "light" | "dark" | "system";
  const THEME_PREFS = ["light", "dark", "system"] as const;
  const THEME_PREF_KEY = "cw:pref:theme";
  // Host pin captured BEFORE we write anything: the host set data-theme itself and
  // did not tag it as our auto write (data-theme-auto). This is the "host keeps
  // control" path the old guard protected — preserved here, just below the user pin.
  const de0 = document.documentElement;
  const hostPinnedTheme =
    (de0.dataset["themeAuto"] ?? "host") === "host" && de0.dataset["theme"] ? de0.dataset["theme"] : null;
  // The Theme picker is shown only when dark is ready AND the embedder hasn't hidden
  // the surface / pane. When it isn't shown we don't read a stored user choice (dark
  // must not leak back in via an old cw:pref:theme), so the default holds.
  const themeUiOffered = THEME_UI_READY && config.settings.enabled && config.settings.theme;
  let themePref: ThemePref = (themeUiOffered ? readPref(THEME_PREF_KEY, THEME_PREFS) : null) ?? "system";
  let setThemePref: (t: ThemePref) => void = (t) => { themePref = t; }; // matchMedia-less fallback
  const getThemePref = (): ThemePref => themePref;
  if (typeof matchMedia === "function") {
    const de = document.documentElement;
    const mq = matchMedia("(prefers-color-scheme: dark)");
    const applyTheme = (): void => {
      if (themePref === "light" || themePref === "dark") { // user pin — wins over host + OS
        de.dataset["theme"] = themePref;
        de.dataset["themeAuto"] = "user";
        return;
      }
      if (hostPinnedTheme) { // "system" but the host pinned a theme → host keeps control
        de.dataset["theme"] = hostPinnedTheme;
        de.dataset["themeAuto"] = "host";
        return;
      }
      // Follow the OS live — but only once dark is offered. Until then default to Light
      // rather than following the OS into an unpolished dark theme.
      de.dataset["theme"] = THEME_UI_READY && mq.matches ? "dark" : "light";
      de.dataset["themeAuto"] = "1";
    };
    applyTheme();
    mq.addEventListener("change", applyTheme, { signal: teardown.signal });
    setThemePref = (t: ThemePref): void => {
      themePref = t;
      if (themeUiOffered) writePref(THEME_PREF_KEY, t);
      applyTheme();
    };
  }

  // Chrome preset (File ▸ Settings ▸ Appearance ▸ Chrome, FIX 2b). Assigned by the
  // toolbar block's applyChrome wiring below; no-ops until then (a chromeless mount
  // has no chrome to swap). Runtime switching is a pure show/hide over the always-
  // built ribbon + minibar, so it preserves all editor state (see applyChrome).
  let getChromePref: () => ChromePreset = () => config.chrome;
  let setChromePref: (p: ChromePreset) => void = () => {};

  // Ctrl+/ — keyboard shortcuts cheat sheet (critique A3). Embedder commands with
  // a keybinding are appended live, so the sheet reflects the actual keymap.
  window.addEventListener(
    "keydown",
    (e) => {
      if (!(e.ctrlKey || e.metaKey) || e.altKey || !keyMatches("/", e) || !surfaces.ownsEvent(e)) return;
      e.preventDefault();
      const cmds = (runtime.commands ?? [])
        .filter((c) => c.keybinding && c.label)
        .map((c) => ({ chord: (Array.isArray(c.keybinding) ? c.keybinding[0] : c.keybinding) as string, label: c.label as string }));
      withShortcutsCheatsheet(({ shortcutsIn, showShortcutsCheatsheet }) => {
        if (teardown.signal.aborted) return;
        showShortcutsCheatsheet(surfaces, [
          { title: say("ribbon.tabReview"), items: fromHost.spellcheck ? shortcutsIn("review") : [] },
          { title: say("ribbon.commands"), items: cmds },
        ], (e) => e.when === "citations" && !features.on("citations"));
      });
    },
    { signal: teardown.signal },
  );

// Backend base URL gates online features. Present ⇒ sync/publish/share; absent ⇒
// fully offline editor (the kill-switch).
const backend: Backend | null = runtime.backendUrl ? new Backend(runtime.backendUrl, runtime.getAuthToken) : null;
const online = backend !== null;
// Join an existing session only makes sense online.
let collabId: string | null = online ? (runtime.collabId ?? null) : null;
let shareLink: string | null = null;
// The host page's address bar belongs to the host: with `manageUrl: false` the
// editor never writes to it. By default a share is reflected as ?collab=<id> so a
// reload re-joins.
const setCollabParam = (docId: string | null): void => {
  if (runtime.manageUrl === false) return;
  try {
    const u = new URL(location.href);
    if (docId === null && !u.searchParams.has("collab")) return;
    if (docId === null) u.searchParams.delete("collab");
    else u.searchParams.set("collab", docId);
    history.replaceState(null, "", u.toString());
  } catch {
    /* best-effort: the host may forbid history access (sandboxed frame) */
  }
};
/** The current page's URL with ?collab=<id>. */
const collabUrl = (docId: string): string => {
  try {
    const u = new URL(location.href);
    u.searchParams.set("collab", docId);
    return u.toString();
  } catch {
    return `${location.origin}${location.pathname}?collab=${docId}`;
  }
};

const reportImport = (r: ImportResult, ms: number): void => {
  console.log(`[docx-import] blocks=${r.doc.blocks.length} warnings=${r.warnings.length} total=${ms.toFixed(1)}ms`);
  for (const w of r.warnings) console.warn(`[docx-import] ${w.code}: ${w.message}`);
};

// Human labels for the import worker's progress phases (shown in the busy overlay).
const IMPORT_PHASE_LABEL: Record<ImportPhase, string> = {
  unzip: say("messages.unzipping"),
  styles: say("messages.readingStyles"),
  parse: say("messages.parsingContent"),
  map: say("messages.buildingDocument"),
};

/** Tell the host the server turned the user away, so it can sign them in again. */
const reportAuthError = (docId: string | null, status: number, message: string): void =>
  runtime.onEvent?.({ type: "authError", docId, status: status === 401 || status === WS_CLOSE.Unauthorized ? 401 : 403, message });

const NOT_SENT = say("messages.commentNotSent");
type ReplyDraft = Omit<CommentDraft, "range">;

let collabVersion = 0;
let sync: SyncClient | null = null;
/** What the server lets this user do with the open document; "none" when it could
 *  not be opened. A document that isn't on the server is the user's own. */
let access: DocumentRole | "none" = "write";
/** What it keeps from them besides. */
let rights: DocumentRights = { history: true, comments: true };
/** Came with the document; see fetchChanges. */
let collabCursor: string | undefined;
let doc: Document;
/** For when there is nothing else to show: US Letter with 1in margins. */
const blankDoc = (): Document => {
  const blank: Document = { section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } }, stylesheet: config.stylesheet, compatSettings: WORD_COMPAT, blocks: [] };
  blank.blocks.push(emptyParagraphFor(blank, freshId()));
  return blank;
};
let sampleDoc: (() => Document) | undefined;
if (collabId !== null && backend) {
  const busy = (loading = showBusy(say("messages.loadingSharedDocument")));
  try {
    const loaded = await loadCollabDocument(backend, collabId);
    collabVersion = loaded.version;
    ({ role: access, rights, cursor: collabCursor } = loaded);
    doc = loaded.doc;
    // We joined an existing session: the Share button reveals this link instead
    // of re-publishing. The address bar already is the link, unless the host
    // manages its own URLs.
    shareLink = runtime.manageUrl === false ? collabUrl(collabId) : location.href;
    console.log(`[collab] loaded ${collabId} at v${collabVersion}`);
  } catch (e) {
    if (runtime.signal?.aborted) return;
    // Dead or refused — don't hang the whole load. Drop collab state, strip ?collab
    // (so a reload doesn't re-fail, unless it may help), and show a blank page nobody can
    // type into: whatever they wrote there would not be the document they asked for.
    console.error("[collab] load failed", e);
    const status = e instanceof AuthError || e instanceof BackendError ? e.status : undefined;
    const later = status === undefined || status >= 500; // it may well open then
    const why = e instanceof Error ? e.message : String(e);
    showNotice([say("messages.couldNotOpenShared", { why }), ...(later ? [say("messages.reloadToTryAgain")] : [])].join(" "), "warning", 0);
    runtime.onEvent?.({ type: "loadError", docId: collabId, message: e instanceof Error ? e.message : String(e), ...(status ? { status } : {}) });
    if (e instanceof AuthError) reportAuthError(collabId, e.status, e.message);
    collabId = null;
    shareLink = null;
    access = "none";
    if (!later) setCollabParam(null);
    doc = blankDoc();
  } finally {
    busy.done();
  }
} else {
  // Only a page with no document of its own shows the example, so it is loaded for that alone.
  try {
    ({ sampleDoc } = await import("./model/sampleDoc"));
    doc = sampleDoc();
  } catch (e) {
    console.warn("[wordcanvas] failed to load the example document:", e);
    showNotice(say("messages.exampleNotLoaded"));
    doc = blankDoc();
  }
}
// Nothing below waits for anything, so from here on the mount runs to its end.
if (runtime.signal?.aborted) return;
mounted = true;

// View-only viewer: hide the editing chrome (ribbon, ruler, replace) and run the
// editor core in readonly mode. Selection, copy, find, zoom, and live remote
// edits all still work.
const readonly = runtime.readonly ?? false;
/** Someone who may only read gets the same bare view. Unlike `readonly` this goes with
 *  the document: a different one, or new rights, brings the chrome back. */
/** The tools are laid out for fingers instead of the ribbon. */
const hasTouchBar = isFingerFirst() && runtime.touch?.bar !== false && runtime.view?.toolbar !== false;
const touchBarOptions = typeof runtime.touch?.bar === "object" ? runtime.touch.bar : {};
let touchBar: TouchBar | null = null;
/** The bar couldn't be loaded. */
let isRibbonBack = false;
const showChromeForAccess = (): void => {
  shell.root.classList.toggle("cw-reader", access === "read");
  shell.root.classList.toggle("cw-commenter", access === "comment"); // without what changes the text
  shell.root.classList.toggle("cw-no-history", !rights.history);
  shell.root.classList.toggle("cw-no-comments", !rights.comments);
  queueMicrotask(() => touchBar?.render());
};
showChromeForAccess();

// A document with no stylesheet of its own adopts the configured default styles
// (the `overrideDefaultStyles` typography, or the library default). A loaded .docx
// always arrives WITH its own stylesheet, so its w:docDefaults/Normal win.
if (!doc.stylesheet) doc = { ...doc, stylesheet: config.stylesheet };

const newEngine = () => createLayoutEngine(fontRegistry, {
  ...(config.cjk.fallbackFont !== undefined ? { cjkFallback: config.cjk.fallbackFont } : {}),
  ...(config.cjk.locale !== undefined ? { cjkLocale: config.cjk.locale } : {}),
  ...(config.cjk.arabicFallbackFont !== undefined ? { arabicFallback: config.cjk.arabicFallbackFont } : {}),
  ...(config.cjk.hebrewFallbackFont !== undefined ? { hebrewFallback: config.cjk.hebrewFallbackFont } : {}),
});
const engine = newEngine();
const t0 = performance.now();
const tree = engine.layout(doc); // cold: every paragraph hits prepareRichInline
const t1 = performance.now();
engine.layout(doc); // warm: 100% prepare-cache hits, pure line-walk + pagination
const t2 = performance.now();
console.log(
  `[canvas-word] blocks=${doc.blocks.length} pages=${tree.pages.length} ` +
    `layout cold=${(t1 - t0).toFixed(1)}ms warm=${(t2 - t1).toFixed(1)}ms`,
);

let syncToolbar: () => void = () => {};
/** Fills the side panel anew, for another document. */
let navAnew: () => void = () => {};
let mailMergeChanged: () => void = () => {};
let syncZoom: (zoom: number) => void = () => {};
let refreshOutline: () => void = () => {};
let refreshStatus: () => void = () => {};
/** The words of the selection, for the status bar and an open Word count dialog. */
let refreshSelectedWords: () => void = () => {};
let openWordCount: () => void = () => {};
// Document-identity / save-state chrome (top-left of the ribbon). Forward-
// declared like the refreshers above so replaceDocument() / onChange (defined
// before the toolbar block builds the widget) can drive them; they stay no-ops
// when the ribbon is disabled (chromeless mount).
let refreshSaveState: () => void = () => {};
// Import fidelity (Move 3): the lossy/adapted-mapping warnings from the last .docx
// open, surfaced as a passive chrome badge — but ONLY in its warning state. `null`
// means no import has happened yet (the in-memory sample, a blank doc); an array
// (possibly empty) means an import completed. The badge renders nothing for `null`
// or an empty array (a clean import is silent by design — a permanent "faithful"
// check would be unearned chrome and would train the eye to ignore this region);
// it appears only when there are warnings to show. Set in openDocxFile; read via
// refreshFidelity.
let importWarnings: string[] | null = null;
let refreshFidelity: () => void = () => {};
let syncQat: () => void = () => {}; // enable/disable the quick-access undo/redo
let resetSaveBaseline: () => void = () => {};
let setDocTitle: (title: string) => void = () => {};
let setDocTitleFromFile: (name: string | null) => void = () => {};
// Filesystem-safe base name for a downloaded export, derived from the document
// title (assigned in the toolbar block; falls back to "document" when chromeless).
let currentDocBaseName: () => string = () => "document";
let refreshRuler: () => void = () => {};
let toggleRuler: () => boolean = () => false;
let refreshVRuler: () => void = () => {};
let toggleVRuler: () => boolean = () => false;
let refreshContextToolbars: () => void = () => {};
// rAF-coalesced variant for the drag-frequency selection hook (see onSelectionChange).
let scheduleRefreshContextToolbars: () => void = () => {};
let openLinkDialog: (anchor: HTMLElement, url?: string) => void = () => {};
let refreshBookmarks: () => void = () => {};
let toggleBookmarks: () => void = () => {};
let refreshReview: () => void = () => {};
let toggleReview: () => void = () => {};
let showReview: (tab: "suggestions" | "comments") => void = () => {};
let showThread: (threadId: string) => void = () => {};
/** Put this into the reply box of a thread. False if it is gone, or a reply is being written. */
let draftReply: (threadId: string, draft: ReplyDraft) => boolean = () => false;
let replyTo: (threadId: string) => void = () => {};
let refreshReviewButtons: () => void = () => {};
// Inspector (Move 2): a right-docked, selection-aware property sheet. Forward-
// declared so the header button and the selection/change hooks can drive it.
let toggleInspector: () => void = () => {};
let refreshInspector: () => void = () => {};
// Minimal-chrome command bar (Move 1): reflects the caret's bold/italic/list/style
// state on its compact buttons. No-op unless chrome === "minimal".
let refreshMinimalBar: () => void = () => {};
let syncMode: () => void = () => {};
let syncCiteStyle: () => void = () => {};
let refreshModes: () => void = () => {}; // which modes may be picked can change with the document
// Develop-mode Document-tree inspector hooks (assigned when the panel is open;
// no-ops otherwise, so non-develop mounts pay nothing). refreshDevPanel re-reads
// the tree on edits; inspectorHoverSink routes the canvas→tree hover signal.
let refreshDevPanel: () => void = () => {};
let inspectorHoverSink: (blockId: string | null) => void = () => {};
let inspectorProbeSink: (probe: InspectorProbe | null) => void = () => {};
// Close the inspector (it captures the live editor) when the editor is rebuilt on
// document replacement. Assigned when the panel opens; no-op otherwise.
let closeDevPanel: () => void = () => {};
// Close the Paragraph dialog when the editor is rebuilt on document replacement —
// an orphaned dialog holds stale paragraph state and would dispatch its OK patch
// into the newly created editor. Assigned when the dialog opens; no-op otherwise.
let closeParaDialog: () => void = () => {};
// Ships a locally-authored review op on the collab review channel (assigned by
// the sync wiring; no-op offline). Forward-declared so editorOpts can reference it.
// The action context handed to custom ribbon buttons' onClick (handle + macro
// helpers). Assigned once the editor handle is built; custom buttons can't fire
// before mount completes, so it's always set by click time.
let ribbonCtx: RibbonActionContext | null = null;
const touchButton = (b: FloatingToolbarButtonSpec) => ({ id: b.id, label: b.label ?? b.tooltip ?? b.id, icon: b.icon, run: () => runCustomButton(b) });
// A custom button gets the same context a custom ribbon button gets; a throwing
// handler is caught rather than surfaced (mirrors the ribbon path).
const runCustomButton = (spec: FloatingToolbarButtonSpec): void => {
  try {
    if (ribbonCtx) spec.onClick(ribbonCtx);
  } catch (err) {
    console.error("[canvas-word] custom context-toolbar button onClick threw", err);
  }
};
// Registered custom commands (the `commands` option), by id. Populated once the
// editor handle + ribbonCtx are built; used by handle.runCommand and the custom
// keybinding listener.
const commandRegistry = new Map<string, EditorCommand>();
// Resolve "Mod" to the concrete platform modifier (⌘ on macOS, Ctrl elsewhere)
// for both conflict detection and matching.
const hostShortcuts = resolveCommandBindings(runtime.commands ?? [], isMac);
const runRegisteredCommand = (id: string): boolean => {
  const cmd = commandRegistry.get(id);
  if (!cmd || !ribbonCtx) return false;
  try {
    // Commands may be async: catch a synchronous throw here AND a rejected
    // promise below, so neither becomes an unhandled rejection.
    const r = cmd.run(ribbonCtx);
    if (r && typeof (r as Promise<void>).then === "function") {
      void (r as Promise<void>).catch((err) => console.error(`[canvas-word] command "${id}" run() rejected`, err));
    }
  } catch (err) {
    console.error(`[canvas-word] command "${id}" run() threw`, err);
  }
  return true;
};
// Opens the Size & Position dialog for the selected shape. Assigned once the ribbon
// machinery is set up (below); the right-click menu reaches it through the editor
// option hook so both surfaces share one implementation.
let openShapeSizePosition: () => void = () => {};
// Assigned with the ribbon.
let focusToolbar: () => void = () => {};
let showFeatures: () => void = () => {};
// What the host can change later. The editor is built anew for each document, and has to
// start with what was set last.
const features = createFeatures(runtime.features, runtime.onFeatureUsed);
const fromHost = { knownUsers: runtime.knownUsers ?? [], spellcheck: runtime.spellcheck ?? null };
const hostOpts = () => ({ knownUsers: fromHost.knownUsers, ...(runtime.avatar ? { avatar: runtime.avatar } : {}), ...(fromHost.spellcheck ? { spellcheck: fromHost.spellcheck } : {}) });
// The host says what is on; what the user chose in Settings counts more.
const autoformatPref = (rule: AutoformatRule): string => `cw:pref:autoformat.${rule}`;
const isAutoformatOn = (rule: AutoformatRule): boolean => {
  const chosen = config.settings.enabled ? readPref(autoformatPref(rule), ["on", "off"]) : null;
  if (chosen) return chosen === "on";
  const { autoformat } = config.behavior;
  return autoformat !== false && (autoformat[rule] ?? isOnByDefault(rule));
};
const takesCitations = (): boolean => !sync || sync.serverProtocol >= 2;
let showMatches: (state: SearchState) => void = () => {};
const editorOpts = {
  takesCitations,
  takesStyles: () => !sync || sync.serverProtocol >= 2,
  shared: () => !!sync,
  // An older server doesn't know the operation, and must not be sent it.
  takesCaptionLists: () => !sync || sync.serverProtocol >= 2,
  surfaces,
  features,
  engine,
  paintOptions: { fontRegistry },
  readonly,
  theme: config.theme,
  behavior: config.behavior,
  autoformat: isAutoformatOn,
  isHostShortcut: (ev: KeyboardEvent) => hostShortcuts.bindings.some((b) => chordMatches(b.chord, ev, isMac)),
  ...(!readonly && (runtime.view?.toolbar ?? true) ? { onFocusToolbar: () => focusToolbar() } : {}),
  onUnplaced: (text: string) => showNotice(say("messages.partGone"), "warning", 0, text),
  // Right-click "Size & Position…" on a selected shape routes here (B2).
  onEditShapeSizePosition: () => openShapeSizePosition(),
  ...(runtime.mode ? { mode: runtime.mode } : {}),
  ...(runtime.allowedModes ? { allowedModes: runtime.allowedModes } : {}),
  ...(runtime.user ? { user: runtime.user } : {}),
  ...(runtime.resolveField ? { resolveField: runtime.resolveField } : {}),
  ...(runtime.citations ? { citations: runtime.citations } : {}),
  ...(collabId !== null ? { docId: collabId } : {}),
  // Right-click "Fill…" / "Outline…" for a selected shape open the SAME shared
  // colour popovers the ribbon and floating toolbar use, anchored to the shape's
  // on-screen rect (issue #244 C1).
  onShapeFillMenu: () => {
    const r = editor.getSelectedShapeRect();
    if (r) shapeFillPopover(r);
  },
  onShapeOutlineMenu: () => {
    const r = editor.getSelectedShapeRect();
    if (r) shapeOutlinePopover(r);
  },
  // In a collab session, ship each recorded local edit to the server.
  onChangeRecorded: (change: Change) => {
    if (sync) sync.localEdit(change.ops);
    else unshared?.push(...change.ops);
  },
  // Review overlay: re-emit changes to the embedder + ship review ops to peers.
  onReviewChanged: (review: ReviewLayer) => {
    runtime.onEvent?.({ type: "reviewChanged", review });
    refreshReview();
    refreshReviewButtons();
    refreshStatus(); // what is suggested to go isn't counted
    refreshOutline(); // nor among the headings
    scheduleRefreshContextToolbars(); // the box of a comment goes when somebody resolves it
  },
  onNotice: (message: string, kind?: "info") => void showNotice(message, kind),
  onReply: (threadId: string) => replyTo(threadId),
  touch: {
    selection: runtime.touch?.selection !== false,
    ...(runtime.touch?.menu === undefined ? {} : { menu: runtime.touch.menu && runtime.touch.menu.map((b) => (typeof b === "string" ? b : touchButton(b))) || null }),
    // The host's own in the bar that this menu stands in for.
    formatting: config.floatingToolbar.enabled ? config.floatingToolbar.buttons.flatMap((b) => (typeof b === "string" ? [] : [touchButton(b)])) : [],
    isFormattingAtCaret: config.floatingToolbar.onCaret,
  },
  hasKeyboard: () => !hasTouchBar || isRibbonBack || touchLayoutOf(shell.root) === "tablet" || (touchBar?.isWriting() ?? touchBarOptions.opens === "writing"),
  room: () => touchBar?.roomAnew() ?? null,
  onKeyboard: () => {
    touchBar?.place();
    if (touchBar) scheduleRefreshContextToolbars();
  },
  onTouchMenu: () => scheduleRefreshContextToolbars(),
  onFind: (text: string | null) => openFind(text),
  onCommentLeft: ({ text, onSettled }: CommentDraft) => void showNotice(NOT_SENT, "warning", 0, text, onSettled),
  onModeChanged: (mode: EditMode) => {
    runtime.onEvent?.({ type: "modeChanged", mode });
    showMode();
    syncMode();
    syncToolbar();
    refreshReview();
    refreshReviewButtons();
  },
  onReviewOpRecorded: (op: ReviewOp) => sync?.localReviewOp(op),
  onPreview: (active: boolean) => sync?.setPaused(active),
  // Broadcast the local caret to collaborators on every move.
  onSelectionChange: (sel: DocSelection | null) => {
    sync?.localPresence(sel);
    // Cell (multi-row/col) selection updates through this hook only — its setter
    // skips the heavy onChange broadcast (it fires per drag-move) — so refresh the
    // context toolbars here too, else the table bar wouldn't appear until a scroll.
    // Coalesced (rAF) because this fires continuously during a drag and refresh reads
    // layout; onChange stays synchronous for typing/caret immediacy.
    scheduleRefreshContextToolbars();
    refreshSelectedWords();
    refreshInspector();
    refreshMinimalBar();
    refreshDevPanel();
  },
  // Develop mode only: the inspector turns this signal on while open (dormant
  // otherwise) — route the hovered block id to the tree for the reverse highlight.
  onInspectorHover: (blockId: string | null) => inspectorHoverSink(blockId),
  onInspectorProbe: (probe: InspectorProbe | null) => inspectorProbeSink(probe),
  // Right-click "Insert/Edit Hyperlink" routes here so it opens the SAME styled
  // link popover the ribbon uses (critique 2.8: no more native prompt(), and one
  // link UI instead of two). Anchored at the caret via a transient element.
  onEditLink: (current: string | null): void => {
    const r = editor.getSelectionAnchorRect();
    const anchor = document.createElement("div");
    anchor.style.cssText = `position:fixed;left:${Math.round(r?.left ?? 120)}px;top:${Math.round((r?.top ?? 90) - zeroOfFixed())}px;` +
      `width:${Math.round(r?.width ?? 0)}px;height:${Math.round(r?.height ?? 16)}px;pointer-events:none;`;
    document.body.appendChild(anchor);
    openLinkDialog(anchor, current ?? ""); // openPop reads the rect synchronously
    anchor.remove();
  },
  onChange: () => {
    syncToolbar();
    refreshOutline();
    refreshStatus();
    refreshSaveState();
    refreshRuler();
    refreshVRuler();
    refreshContextToolbars();
    refreshBookmarks();
    refreshInspector();
    refreshMinimalBar();
    refreshDevPanel();
    mailMergeChanged();
  },
  onSearchChange: (state: SearchState) => showMatches(state),
  onZoomChange: (z: number) => {
    if (!applyingFit) autoFit = false; // a manual zoom (controls / Ctrl+wheel) exits fit-width mode
    syncZoom(z);
    refreshStatus();
    refreshRuler();
    refreshVRuler();
    refreshContextToolbars();
  },
};
/** Options that follow from what the server allows. */
const accessOpts = () =>
  access === "write" ? {}
  : access === "comment" ? { mode: "view" as const, allowedModes: ["view" as const], commentOnly: true }
  : { mode: "view" as const, allowedModes: ["view" as const] };
if (hasTouchBar) shell.root.classList.add("cw-touched"); // or the ribbon would be there until it is loaded
let editor = createEditor(app, doc, { ...editorOpts, ...hostOpts(), ...accessOpts() });
let leaveStyles: () => void = () => {};
/** While the text can't be changed, what changes it isn't offered beside it either. */
const showMode = (): void => {
  const viewing = editor.getMode() === "view";
  shell.root.classList.toggle("cw-viewing", viewing);
  if (viewing) leaveStyles();
  queueMicrotask(() => touchBar?.render()); // once the rest knows of it
};
showMode();
// A click on the tools, the outline, a ruler or the status bar leaves the keyboard with the
// text. A finger doesn't call up the keys with it.
for (const part of [shell.toolbar, shell.outline, shell.ruler, shell.vruler, shell.statusbar]) {
  const isField = (e: Event): boolean => (e.target as Element).closest("input, textarea, select, a") !== null;
  part.addEventListener("mousedown", (e) => {
    if (!isField(e) && !(e.target as Element).closest("[draggable=true]")) e.preventDefault();
  });
  // Not "click", which a disabled button doesn't have. It comes before that, so a dialog that
  // opens can still take the keyboard. And not without the press: what lay over the part may
  // have closed with it, and belong to another editor.
  let pressed = false;
  part.addEventListener("pointerdown", () => { pressed = true; });
  part.addEventListener("pointerup", (e) => {
    if (pressed && !isField(e) && (e.pointerType !== "touch" || document.activeElement !== document.body)) editor.focus();
    pressed = false;
  });
}

// Media retention: declare which mediaIds this mount's CURRENT document
// references (read live at prune time — `doc` is reassigned on replacement).
// pruneOrphanMedia() (called on document replacement) evicts the rest.
const unregisterMediaRetention = registerMediaRetention(() => {
  const ids = mediaIdsOf(doc);
  forEachReviewImage(editor.getReview(), (img) => void (img.mediaId && ids.add(img.mediaId)));
  return ids;
});

/** Lay out again with a font that has just arrived. Most documents don't use it, and keep what
 *  they have. */
const fontArrived = (family: string): void => {
  if (fontRegistry.used.has(family)) editor.refreshFonts();
  else forgetWidths(); // another editor on this page may have measured with it
};

// When the bundled CJK fallback is active, load it lazily (it's multi-MB; blocking
// first paint on it would penalize Latin-only documents) and re-lay-out once it
// arrives so CJK widths re-measure against the bundled face instead of the browser's
// interim system substitute. A custom fallback family is already loaded eagerly by
// loadEditorFonts; an explicit "" opt-out skips this entirely.
if (config.cjk.fallbackFont === CJK_FONT_FAMILY) {
  teardown.signal.addEventListener("abort", watchForMoreCjk(() => fontArrived(CJK_FONT_FAMILY)));
  void loadCjkFallbackFont().then((ok) => {
    // The fetch is uncancellable; if the editor was destroyed while it was in
    // flight, skip — refreshFonts() would touch a torn-down editor/root.
    if (!ok || teardown.signal.aborted) return;
    fontArrived(CJK_FONT_FAMILY);
  });
}

// Same lazy-load pattern for the bundled Arabic fallback. Arabic text needs
// contextual joining (GSUB) that browser system fallbacks rarely supply correctly
// in canvas; once the bundled face loads, re-layout re-measures Arabic runs against
// it so the screen matches the PDF export exactly.
if (config.cjk.arabicFallbackFont === ARABIC_FONT_FAMILY) {
  void loadArabicFallbackFont().then((ok) => {
    if (!ok || teardown.signal.aborted) return;
    fontArrived(ARABIC_FONT_FAMILY);
  });
}

// Same lazy-load pattern for the bundled Hebrew fallback; once it loads, re-layout
// re-measures Hebrew runs against it so the screen matches the PDF export.
if (config.cjk.hebrewFallbackFont === HEBREW_FONT_FAMILY) {
  void loadHebrewFallbackFont().then((ok) => {
    if (!ok || teardown.signal.aborted) return;
    fontArrived(HEBREW_FONT_FAMILY);
  });
}

// Drawing-grid view state (persisted across document replacement, since the
// editor — and its paint layer — is rebuilt on docx open / setDocument). Seeded
// from the embedder's `view` options. Ruler visibility is DOM-class state on the
// shell, which survives a rebuild, so it isn't tracked here.
const gridView = {
  show: runtime.view?.grid ?? false,
  snap: runtime.view?.snapToGrid ?? false,
  spacingPx: runtime.view?.gridSpacingPx ?? config.behavior.gridSpacingPx,
};
// Formatting-marks visibility — same "survives a paint-layer rebuild" treatment
// as the grid (re-seeded via applyGridView below).
let showFormattingMarks = runtime.view?.formattingMarks ?? false;
const applyGridView = (): void => {
  editor.setGridSpacing(gridView.spacingPx);
  editor.setShowGrid(gridView.show);
  editor.setSnapToGrid(gridView.snap);
  editor.setShowFormattingMarks(showFormattingMarks);
};
applyGridView();

// Initial ruler visibility (both default on; always hidden in readonly, whose
// only ruler interaction — indent drag — is an edit). Shared by the ruler blocks
// and the View-tab toggle buttons below.
const showHRuler = !readonly && (runtime.view?.ruler ?? !hasTouchBar);
const showVRuler = !readonly && (runtime.view?.verticalRuler ?? !hasTouchBar);

// Initial zoom (what the reader opens at). One-time at mount — later docx opens
// reset to 100%, like a fresh document.
if (runtime.view?.zoom != null) editor.setZoom(runtime.view.zoom);

// Listeners notified whenever a remote change is applied (the activity panel,
// Part 3, registers here).
const remoteChangeListeners: Array<(change: Change) => void> = [];
/** Who else has the document open. */
let othersHere: Participant[] = [];

/** Rights can change while the document is open. The server enforces them either way;
 *  this makes the editor offer what the user can really do. What an editor allows is
 *  fixed when it is created, so it takes a new one, showing the same document. */
const setAccess = (next: DocumentRole): void => {
  if (next === access) return;
  access = next;
  const [review, zoom, scrollTop, draft] = [editor.getReview(), editor.getZoom(), app.scrollTop, editor.takeCommentDraft()];
  replaceDocument(editor.getDocument());
  editor.seedReview(review);
  if (!(hasTouchBar && autoFit)) editor.setZoom(zoom); // or it fits already
  app.scrollTop = scrollTop;
  if (draft && !editor.openCommentDraft(draft)) showNotice(NOT_SENT, "warning", 0, draft.text, draft.onSettled);
  sync?.setPaused(false); // the old editor's preview, if any, went with it
};

const setRights = (next: DocumentRights): void => {
  if (next.history === rights.history && next.comments === rights.comments) return;
  rights = next;
  showChromeForAccess();
  if (!rights.history) closeHistory();
  refreshReview();
};

const mayComment = (): boolean => rights.comments && (access === "comment" || (access === "write" && editor.getMode() !== "view"));

/** The server refused a comment, a reply or something done with one. What somebody wrote
 *  goes back to where they wrote it or, if they can't write there any more, into a notice. */
const takeBack = (docId: string, op: ReviewOp, status: number, message: string): void => {
  // As it is now: with what they replied to themselves, at the place where the text is.
  const thread = op.type === "addThread" ? (editor.getReview().threads.find((t) => t.id === op.t.id) ?? op.t) : null;
  const me = runtime.user?.id ?? "anon";
  const written = thread?.comments ?? (op.type === "addComment" ? [op.c] : op.type === "editComment" ? [{ body: op.body, mentions: [], author: { id: me } }] : []);
  // A document that is shared can have comments of others, from a Word file.
  const own = written.filter((c) => c.author.id === me);
  const textOf = (comments: typeof own): string => comments.map((c) => textOfRuns(c.body)).join("\n\n").trim();
  const [text, ownText] = [textOf(written), textOf(own)];
  let onSettled: (() => void) | undefined;
  const settled = ownText ? new Promise<void>((resolve) => (onSettled = resolve)) : undefined;
  const draft = { text, mentions: written.flatMap((c) => c.mentions ?? []), why: say("messages.notSavedBecause", { why: message }), onSettled };
  editor.dropReviewOp(op);
  const back =
    text !== "" && own.length === written.length && mayComment() &&
    (thread ? editor.openCommentDraft({ ...draft, range: thread.anchor }) : op.type === "addComment" && draftReply(op.threadId, draft));
  if (text === "" || back) showNotice(draft.why, "warning");
  else showNotice(draft.why, "warning", 0, text, onSettled);
  const what = /Suggestion$/.test(op.type) ? "suggestion" : op.type === "addComment" ? "reply" : op.type === "addThread" || op.type === "editComment" ? "comment" : "other";
  runtime.onEvent?.({ type: "refused", docId, status, message, what, ...(settled ? { text: ownText, settled } : {}) });
};

/** The comments and suggestions of a shared document couldn't be loaded, which is tried again. */
let reviewMissing = false;

/** Edits made while a document is being shared, i.e. after its snapshot was taken. */
let unshared: Op[] | null = null;

let unsavedNotice: (() => void) | null = null;
const closeUnsavedNotice = (): void => {
  unsavedNotice?.();
  unsavedNotice = null;
};
teardown.signal.addEventListener("abort", closeUnsavedNotice);

// Build a SyncClient for `docId` wired to the current editor + identity + the
// presence/event callbacks. Used by both the join path and goOnline. `shared` is
// given by the latter: the document as it was sent to the server.
const connectSync = (docId: string, startVersion: number, cursor?: string, shared?: Document): SyncClient => {
  const b = backend!;
  const uploaded = new Set<string>(shared ? mediaIdsOf(shared) : mediaIdsOf(doc));
  const s = new SyncClient({
    wsUrl: b.wsUrl,
    docId,
    // Whichever editor is showing the document: a change of rights rebuilds it.
    editor: {
      getDocument: () => editor.getDocument(),
      applyRemote: (...args) => editor.applyRemote(...args),
      applyRemoteReviewOp: (op) => editor.applyRemoteReviewOp(op),
      getReview: () => editor.getReview(),
      seedReview: (layer) => editor.seedReview(layer),
      setPeerPresence: (siteId, user, selection) => editor.setPeerPresence(siteId, user, selection),
      removePeer: (siteId) => editor.removePeer(siteId),
    },
    startVersion,
    startDocument: shared,
    user: runtime.user,
    ...(b.usesTokens ? { getToken: (renew: boolean) => b.token(docId, { renew }), tokenLeft: () => b.tokenLeft(docId) } : {}),
    fetchChanges: (since) => fetchChanges(b, docId, since, cursor),
    fetchReview: () => loadCollabReview(b, docId),
    post: (what) => postLarge(b, docId, what),
    reviewSeeded: shared !== undefined,
    media: {
      upload: (ops) => {
        const fresh = [...mediaIdsInOps(ops)].filter((id) => !uploaded.has(id));
        if (fresh.length === 0) return undefined;
        return uploadMedia(b, docId, fresh).then(() => fresh.forEach((id) => uploaded.add(id)));
      },
      download: (ops) => {
        const missing = [...mediaIdsInOps(ops)].filter((id) => !mediaStore().has(id));
        missing.forEach((id) => uploaded.add(id));
        return missing.length > 0 ? downloadMedia(b, docId, missing) : undefined;
      },
      toWire: portableOps,
      fromWire: localiseOps,
    },
    onUserEntered: (siteId, user) => runtime.onEvent?.({ type: "userEntered", siteId, user }),
    onUserLeave: (siteId, user) => runtime.onEvent?.({ type: "userLeave", siteId, user }),
    onPresence: (participants) => {
      othersHere = participants;
      runtime.onEvent?.({ type: "presence", participants });
    },
    onRemote: (change: Change) => {
      for (const l of [...remoteChangeListeners]) l(change);
    },
    onLost: (text, { ops, userId }, by) => {
      const name = `${by?.firstName ?? ""} ${by?.lastName ?? ""}`.trim();
      const isMe = userId !== undefined && userId === runtime.user?.id;
      showNotice(
        ops.some((op) => op.type === "setDocument")
          ? isMe ? say("messages.youRestored") : name ? say("messages.nameRestored", { name }) : say("messages.somebodyRestored")
          : isMe ? say("messages.youDeleted") : name ? say("messages.nameDeleted", { name }) : say("messages.somebodyDeleted"),
        "warning", 0, text,
      );
    },
    onStatus: (status) => {
      runtime.onEvent?.({ type: "connectionChanged", state: status.state, pending: status.pending });
      refreshSaveState();
      if (status.unsaved !== "long") closeUnsavedNotice();
      else unsavedNotice ??= showNotice(say("messages.cantSaveNow"), "warning", 0);
    },
    onReviewLoaded: (loaded) => {
      reviewMissing = !loaded;
      refreshReview();
    },
    onRole: (role, may) => {
      setRights(may);
      setAccess(role);
      syncToolbar(); // what the server takes is known now
    },
    onRefused: (code, message, op) => {
      if (s.status().state === "failed") {
        const mode = editor.getMode();
        editor.setMode("view");
        if (s.refusedEdit && code !== 403 && code !== 404) {
          unsavedNotice = showNotice(say("messages.changeRefused", { why: message }), "warning", 0, {
            [say("messages.downloadACopy")]: () => void exportBlob("docx", "keep").then((copy) => downloadBlob(copy, `${currentDocBaseName()}.docx`), () => showNotice(say("messages.notExported"), "warning")),
            [say("messages.undoThatChange")]: () => {
              s.leaveOutRefused();
              editor.setMode(mode);
            },
          });
        } else {
          const why = code === 401 || code === WS_CLOSE.Unauthorized ? say("messages.signInAgain")
            : code === 403 || code === WS_CLOSE.Forbidden ? say("messages.noLongerAllowed") : message;
          showNotice([say("messages.disconnected", { why }), ...(s.status().pending > 0 ? [say("messages.downloadToKeep")] : [])].join(" "), "warning", 0);
        }
      } else if (op) {
        takeBack(docId, op, code, message);
      } else {
        showNotice(say("messages.notSavedBecause", { why: message }), "warning");
      }
      if (code === 401 || code === 403 || code === WS_CLOSE.Unauthorized || code === WS_CLOSE.Forbidden) reportAuthError(docId, code, message);
    },
  });
  s.connect();
  return s;
};

if (collabId !== null && backend) sync = connectSync(collabId, collabVersion, collabCursor);

// Closing the tab with edits the server doesn't have would lose them. So would what was typed where
// there is no place for it any more; as soon as a message says so, that asks (app/notice.ts).
window.addEventListener(
  "beforeunload",
  (e) => {
    if ((sync?.status().pending ?? 0) > 0 || editor.holdsText()) e.preventDefault();
  },
  { signal: teardown.signal },
);

// Assigned by the toolbar block; shows the built-in share dialog (used when the
// embedder didn't supply onShareLink).
let showShareDialog: (link: string) => void = () => {};
// Assigned by the activity panel block; toggles the who/when/what-kind drawer.
let toggleActivity: () => void = () => {};
/** Open that drawer. False if there is no history, or not for this user. */
let showHistory: () => boolean = () => false;
// Assigned there too: an old version of a document that is no longer open.
let closeVersionPreview: () => void = () => {};
let showVersions: () => void = () => {};
/** All of it, when the user has no right to the history any more. */
let closeHistory: () => void = () => {};
/** A second editor, for looking at another document. */
const mountReadonly = (host: HTMLElement, shown: Document, onSelectionChange?: (selection: DocSelection | null) => void): Editor =>
  createEditor(host, shown, { engine: newEngine(), paintOptions: { fontRegistry }, surfaces, readonly: true, theme: config.theme, behavior: config.behavior, ...(onSelectionChange ? { onSelectionChange } : {}) });

// Hand a share link to the embedder's handler, or fall back to the built-in dialog.
const surfaceShareLink = (link: string, docId: string): void => {
  if (runtime.onShareLink) runtime.onShareLink(link, docId);
  else showShareDialog(link);
};

// Publish the current document ONCE and switch this editor into a live collab
// session, reflecting it in the URL and surfacing a share link. Online only.
//
// Idempotent: once published this session (or joined via a ?collab link, which
// pre-sets shareLink), later calls just re-surface the cached link — no second
// POST /docs, no WebSocket teardown. Live edits already converge through the
// sync socket, so the server snapshot never needs re-posting. Used by the Share
// button and the public share() API.
const goOnlineWithCurrentDoc = async (): Promise<string> => {
  if (access === "none") throw new Error("the document could not be opened");
  if (!backend) throw new Error("cannot share: offline (no backendUrl)");
  // Already shared — reuse the existing link instead of forking a new document.
  if (collabId && shareLink) {
    surfaceShareLink(shareLink, collabId);
    return shareLink;
  }
  const busy = showBusy(say("messages.creatingShareLink"));
  const shared = editor.getDocument();
  const during: Op[] = (unshared = []);
  let docId: string;
  let cursor: string | undefined;
  try {
    ({ docId, cursor } = await publishDocument(backend, shared, runtime.user));
  } catch (e) {
    if (e instanceof AuthError) reportAuthError(null, e.status, e.message);
    throw e;
  } finally {
    unshared = null;
    busy.done();
  }
  sync?.destroy();
  collabId = docId;
  collabVersion = 0;
  sync = connectSync(docId, 0, cursor, shared);
  sync.localEdit(during);
  // Comments and suggestions made before sharing have never left this editor.
  const review = editor.getReview();
  for (const s of review.suggestions) sync.localReviewOp({ type: "addSuggestion", s });
  for (const t of review.threads) sync.localReviewOp({ type: "addThread", t });
  shareLink = collabUrl(docId);
  setCollabParam(docId);
  console.log(`[collab] published, sharing ${docId}`);
  runtime.onEvent?.({ type: "shared", docId, url: shareLink });
  surfaceShareLink(shareLink, docId);
  return shareLink;
};

// Replace the open document (docx import): tear down and rebuild the editor.
// The layout engine instance is reused (cheap to keep its allocations), but its
// caches MUST be dropped first — see engine.reset() below.
const replaceDocument = (next: typeof doc): void => {
  closeDevPanel(); // the inspector captures the outgoing editor — drop it first
  closeParaDialog(); // ditto for the Paragraph dialog (stale editor reference)
  editor.destroy();
  // Drop the outgoing document's layout caches. The shared engine keys cached
  // lines by (block id, revision, width); the docx importer re-mints ids from i0
  // at revision 0, so the new document collides with the old one and would render
  // the two merged unless we clear first.
  engine.reset();
  dropPendingCjk();
  doc = next;
  // The outgoing document's media (bytes + blob: URLs) would otherwise stay
  // resident for the rest of the session — the editor was just rebuilt (fresh
  // undo history), so this is the undo-safe moment to evict what the incoming
  // document doesn't reference.
  pruneOrphanMedia();
  editor = createEditor(app, doc, { ...editorOpts, ...hostOpts(), ...accessOpts() });
  applyGridView(); // re-seed grid state onto the fresh paint layer
  showChromeForAccess(); // before the rulers, which can't be drawn while hidden
  showMode();
  refreshOutline();
  refreshStatus();
  refreshRuler();
  refreshVRuler();
  refreshModes();
  refreshReviewButtons();
  syncToolbar(); // also the style gallery, which draws with the outgoing editor until it's rebuilt
  navAnew();
  resetSaveBaseline(); // fresh editor ⇒ change head is back at 0; re-baseline "clean"
  window.__cw = { doc, tree: undefined, engine, editor, createLayoutEngine, sampleDoc, stressDoc, persist };
  if (hasTouchBar && autoFit) fitAgain();
};

/** Closes the message about the changes that the file opened last couldn't keep. */
let acceptedNotice = (): void => {};
// A freshly opened/set document is a NEW document: drop any live collab session
// so the next Share publishes a fresh doc/link (fork), and clear ?collab.
// Publishing is lazy — it happens on the first Share click, not on open.
const detachCollabSession = (): void => {
  sync?.destroy();
  sync = null;
  closeUnsavedNotice();
  acceptedNotice(); // it was about the file before
  access = "write"; // a copy of their own
  rights = { history: true, comments: true };
  collabId = null;
  shareLink = null;
  collabVersion = 0;
  setCollabParam(null);
  closeVersionPreview();
};

// Programmatic document swap (the builder / data-binding path): same teardown
// as a docx open, but the caller hands a ready Document. Clone defensively so
// later caller-side mutations (or a re-used builder) can't alias editor state,
// and preserve the viewport (zoom + scroll) so live rebuilds don't jump.
const setDocumentFromApi = (next: Document): void => {
  const clone = soundDocument(structuredClone(next));
  // A doc with no stylesheet adopts the configured defaults before we mint any
  // empty paragraph from it (a real .docx always brings its own — see config).
  if (!clone.stylesheet) clone.stylesheet = config.stylesheet;
  if (clone.blocks.length === 0) clone.blocks.push(emptyParagraphFor(clone, freshId()));
  const scrollTop = app.scrollTop;
  const zoom = editor.getZoom();
  detachCollabSession();
  replaceDocument(clone);
  if (!(hasTouchBar && autoFit)) editor.setZoom(zoom); // or it fits already
  requestAnimationFrame(() => {
    app.scrollTop = Math.min(scrollTop, Math.max(0, app.scrollHeight - app.clientHeight));
  });
};

/** What is said about a file in another language. If it can't be loaded in time, it is said in English. */
const fileNotes = async () => (hasOwnTexts() ? inTime(import("./ui/fileNotes")).catch(() => undefined) : undefined);
const whyNot = async (e: unknown): Promise<string> => (await fileNotes())?.whyNotOpened(e) ?? (e instanceof Error ? e.message : String(e));

/** `chosen` by the user, on their computer: a host may write its own back by itself. */
const openDocxFile = async (file: File | ArrayBuffer, chosen = false): Promise<void> => {
  const i0 = performance.now();
  const busy = showBusy(say("messages.openingDocument"));
  try {
    const result = await importDocx(file, {
      tracked: true,
      onProgress: (phase, pct) => busy.update(`${IMPORT_PHASE_LABEL[phase]}…`, pct),
    });
    reportImport(result, performance.now() - i0);
    const notes = result.warnings.length > 0 ? await fileNotes() : undefined;
    const told = (w: ImportResult["warnings"][number]): string => notes?.warningText(w) ?? w.message;
    detachCollabSession();
    replaceDocument(result.doc);
    if (result.review) editor.seedReview(result.review);
    importWarnings = result.warnings.map(told); // drive the fidelity badge (Move 3)
    refreshFidelity();
    setDocTitleFromFile(file instanceof File ? file.name : null); // reflect the opened file's name
    const accepted = result.warnings.find((w) => w.code === "changes-accepted");
    acceptedNotice = accepted ? showNotice(told(accepted) + (chosen ? ` ${say("messages.fileUnchanged")}` : ""), "warning", 0) : () => {}; // until closed: saving over the file would lose them
    runtime.onEvent?.({ type: "imported", warnings: result.warnings });
  } catch (e) {
    console.error("[docx-import]", e);
    const name = file instanceof File ? file.name : "document";
    showNotice(say("messages.couldNotOpenFile", { name, why: await whyNot(e) }), "warning");
  } finally {
    busy.done();
  }
};

// What becomes of suggestions in the file: "reject" (the original, for the public
// handle by default) and "accept" make a clean one; "keep" writes tracked changes and
// comments that Word understands, and is what a download from the toolbar does, so that nothing
// is lost. What a host's onSave gets is the host's choice (saveTracked).
// A PDF is always clean.
const exportReviewed = (format: ExportFormat, tracked: TrackedExport = "reject"): Promise<{ bytes: Uint8Array; warnings: ExportWarning[] }> => {
  const review = editor.getReview();
  if (tracked === "keep" && format === "docx") return exportDocument(editor.getDocument(), format, config.fonts, config.cjk, review);
  return exportDocument(bakeReview(editor.getDocument(), review, tracked === "accept" ? "accept" : "reject"), format, config.fonts, config.cjk);
};
const toolbarExport: TrackedExport = runtime.onSave ? (runtime.saveTracked ?? "reject") : "keep";
const blobFor = (format: ExportFormat, bytes: Uint8Array): Blob =>
  new Blob([bytes as BlobPart], { type: format === "pdf" ? PDF_MIME : DOCX_MIME });
const sayWhatIsMissing = (warnings: ExportWarning[], format: ExportFormat = "pdf"): void => {
  // Linked images blocked by the host's CORS policy embed as gray placeholder
  // boxes — raise a visible notice so it isn't a silent surprise (the editor
  // shows the images fine; only reading their bytes for export is CORS-gated).
  const extImg = warnings.find((w) => w.code === "image-external-unfetchable");
  if (extImg) {
    const n = extImg.count;
    showNotice(
      say("messages.linkedImages", { n, format: format.toUpperCase() }),
      "warning",
    );
  }
  if (format === "pdf" && warnings.some((w) => w.code === "image-format-unsupported" || (w.code === "image-unresolved" && !extImg))) {
    showNotice(say("messages.picturesNotInPdf"), "warning");
  }
  if (format === "docx") {
    const among = (...codes: string[]): boolean => warnings.some((w) => codes.includes(w.code));
    const where = [
      ...(among("review-in-controls") ? [say("messages.whereFormFields")] : []),
      ...(among("review-in-fields") ? [say("messages.whereFields")] : []),
      ...(among("review-structure", "review-links") ? [say("messages.whereStructure")] : []),
    ];
    if (where.length > 0) showNotice(say("messages.suggestionsUnmarked", { where: where.join(say("messages.and")) }), "warning");
    if (among("comments-outside-body")) showNotice(say("messages.commentsNotInWord"), "warning");
  }
  const missing = warnings.find((w) => w.code === "character-missing")?.detail?.split(" ");
  if (missing) showNotice(say("messages.charactersMissing", { characters: `${missing.slice(0, 20).join(" ")}${missing.length > 20 ? " \u2026" : ""}` }), "warning");
};
/** Export to a Blob — backs the public handle's exportDocx()/exportPdf(). */
const exportBlob = async (format: ExportFormat, tracked?: TrackedExport): Promise<Blob> => {
  const { bytes } = await exportReviewed(format, tracked);
  return blobFor(format, bytes);
};

const exportText = async (format: TextFormat): Promise<Blob> => {
  const { exportText: write } = await import("./export/text");
  return write(bakeReview(editor.getDocument(), editor.getReview(), "reject"), format, currentDocBaseName(), pageOfBlockMap(editor.getDocumentPages()), document.documentElement.lang, tokensOn(editor.getDocumentPages()));
};

/** The print dialog, on the PDF. Rejects if the document can't be exported. */
const print = async (): Promise<void> => {
  const busy = showBusy(say("common.preparingToPrint"));
  try {
    const toPrint = async (): Promise<Blob> => {
      const { bytes, warnings } = await exportReviewed("pdf");
      sayWhatIsMissing(warnings);
      return blobFor("pdf", bytes);
    };
    if (!(await printPdf(toPrint))) showNotice(say("messages.popupBlocked"), "warning");
  } finally {
    busy.done();
  }
};
/** There is only one table of contents: where it is already, it is updated. */
const insertContents = (): void => {
  if (editor.getDocument().blocks.some(isContentsEntry)) return editor.openContentsUpdate();
  editor.dispatch(insertTocCmd());
  editor.focus();
};
/** What somebody has decided about already: to leave it, or that updating doesn't change it. */
let knownOutdated: string | undefined;
/** Before a PDF is made for a person: are its contents and lists of captions up to date? */
const withCurrentLists = (go: () => void): void => {
  const look = (): ReturnType<typeof outdatedIn> => outdatedIn(bakeReview(editor.getDocument(), editor.getReview(), "reject"));
  const outdated = look();
  if (!outdated || outdated.state === knownOutdated) return go();
  const { contents, lists } = outdated;
  const what = contents
    ? (["outdatedContents", "outdatedContentsAndList", "outdatedContentsAndLists"] as const)[Math.min(lists.length, 2)]!
    : lists.length === 1 ? "outdatedList" : "outdatedLists";
  if (editor.getMode() === "view") {
    knownOutdated = outdated.state;
    showNotice(say(`app.${what}InPdf`), "info");
    return go();
  }
  withOutdatedDialog(({ openOutdatedDialog }) => openOutdatedDialog({
    surfaces,
    says: say(`app.${what}`),
    onUpdate: () => {
      editor.dispatch(updateOutdatedCmd(outdated));
      const left = look();
      knownOutdated = left?.state;
      if (left) showNotice(editor.getMode() === "suggest"
        ? say("app.newLinesAreSuggestions")
        : say("app.notAllUpdated"), "info");
      go();
    },
    onLeave: () => {
      knownOutdated = outdated.state;
      go();
    },
  }));
};
const showPrint = runtime.view?.print ?? true;
const printFromUi = (): void => withCurrentLists(() => void print().catch((e) => {
  console.error("[print] failed", e);
  showNotice(say("messages.notPrinted"), "warning");
}));
teardown.signal.addEventListener("abort", forgetPrinted);
if (showPrint) {
  window.addEventListener(
    "keydown",
    (e) => {
      if (e.defaultPrevented || !(e.ctrlKey || e.metaKey) || e.altKey || e.shiftKey || !keyMatches("p", e) || !surfaces.ownsEvent(e)) return;
      e.preventDefault();
      if (!e.repeat) printFromUi();
    },
    { signal: teardown.signal },
  );
}

// ---- comparing with another version ----------------------------------------

/** Show what is different between two documents, over the editor and without touching it. */
const showComparison = async (before: Version, after: Version): Promise<CompareResult> => {
  const { openComparison } = await import("./compare/openComparison");
  teardown.signal.throwIfAborted();
  const result = await openComparison(
    {
      root: shell.root,
      surfaces,
      signal: teardown.signal,
      busy: showBusy,
      mount: mountReadonly,
      toDocx: async (both, compared) => blobFor("docx", (await exportDocument(both, "docx", config.fonts, config.cjk, undefined, compared)).bytes),
      // Not to the host's onSave: that is for the document itself.
      save: (file) => downloadBlob(file, say("messages.docx", { name: currentDocBaseName() })),
      onError: (message) => showNotice(message, "warning"),
      onClosed: () => {
        if (!teardown.signal.aborted) editor.focus();
      },
    },
    before,
    after,
  );
  features.used("compare");
  return result;
};
/** What was changed between two versions, for a preview. */
const changesBetween = async (before: Document, after: Document, signal: AbortSignal): Promise<{ count: number; mount(host: HTMLElement): () => void }> =>
  (await import("./compare/inPreview")).changesBetween(before, after, signal, mountReadonly);
/** The document as it would be with every suggestion accepted, which is also how a file is read. */
const documentNow = (): Version => ({ doc: bakeReview(editor.getDocument(), editor.getReview(), "accept"), name: say("messages.thisDocument"), author: "this document" });
const compareWith = async (other: Document | ArrayBuffer | File): Promise<CompareResult> => {
  if (other instanceof ArrayBuffer) return showComparison(documentNow(), { doc: (await importDocx(other.slice(0))).doc, name: say("messages.theOtherDocument"), author: "the other document" });
  if (other instanceof Blob) return showComparison(documentNow(), { doc: (await importDocx(other)).doc, name: other.name });
  return showComparison(documentNow(), { doc: other, name: say("messages.theOtherDocument"), author: "the other document" });
};
const reportCompare = async (e: unknown): Promise<void> => {
  const why = await whyNot(e);
  if (!teardown.signal.aborted) showNotice(say("messages.couldNotCompare", { why }), "warning");
};

// ---- demo toolbar (app chrome, not editor core) ----------------------------

// One function assigned by the find-bar block below; the ribbon's Find button
// and the global Ctrl+F shortcut share it.
let openFind: (text?: string | null) => void = () => {};
/** Scrolls a panel at the side until all of what `field` is in can be seen between the bars. */
const intoPane = (field: Element): void => {
  let pane = field.parentElement;
  while (pane && pane !== shell.root && !/auto|scroll/.test(getComputedStyle(pane).overflowY)) pane = pane.parentElement;
  if (!pane || pane === shell.root || !touchBar) return;
  // In an editor as tall as its document it is the page around it that scrolls, and the bars go along with it.
  for (let times = 0; times < 4; times++) {
    const room = touchBar.roomAnew();
    const [box, area] = [(field.closest(".cw-reply-box") ?? field).getBoundingClientRect(), pane.getBoundingClientRect()];
    const [top, bottom] = [Math.max(area.top, room.top) + 8, Math.min(area.bottom, room.bottom) - 8];
    // Not enough room for it: what the host has over the editor makes some.
    const over = shell.root.getBoundingClientRect().top - seenOfWindow().top;
    if (times === 0 && bottom - top < box.height && over > 1 && scrollAlong(shell.root, over)) continue;
    const by = box.bottom > bottom ? Math.min(box.bottom - bottom, box.top - top) : Math.min(0, box.top - top);
    if (Math.abs(by) < 1 || !scrollAlong(pane, by)) return;
  }
};
/** Whether the field in a panel is kept in view. */
let followsPaneField = false;
/** Under the bar for fingers, whatever the keyboard covers. */
let placeFind: () => void = () => {};
let closeFind: () => void = () => {};

// View-only (or an embedder that opts out via view.toolbar): visually hide the
// editing ribbon, but keep the block running so the side drawers it wires up
// (outline navigation, bookmarks) still build and show.
const toolbar = shell.toolbar;
const showToolbar = !readonly && (runtime.view?.toolbar ?? true);
if (!showToolbar) toolbar.style.display = "none";
// Popover anchor: an element to anchor under (ribbon / floating-toolbar button) or a
// bare viewport rect (the right-click menu path, where the shape's on-screen rect is
// the anchor — the menu row is already gone by the time the action runs).
type PopoverAnchor = HTMLElement | { left: number; top: number; width: number; height: number };
// Drawing-shape fill/outline pickers: defined inside the ribbon block (they reuse
// its colour-popover machinery) but also called from the floating shape context
// toolbar registered further below, so their handles are hoisted here. No-ops until
// the ribbon block assigns them (a doc with no ribbon has no popover chrome anyway).
let shapeFillPopover: (anchor: PopoverAnchor) => void = () => {};
let shapeOutlinePopover: (anchor: PopoverAnchor) => void = () => {};
if (toolbar) {
  // ===== Word-style tabbed ribbon ==========================================
  // A tab strip drives a stack of panels (one visible at a time). Each panel
  // holds labeled groups of controls. The Home tab mirrors Word's layout; the
  // app's other real commands live on Insert / Layout / Table / View. Features
  // the engine/renderer can't do yet render as disabled stubs (greyed, tooltip).
  const CARET =
    `<svg class="caret" viewBox="0 0 8 8" fill="none" stroke="currentColor" ` +
    `stroke-width="1.2" stroke-linecap="round" stroke-linejoin="round"><path d="M1.5 3 4 5.5 6.5 3"/></svg>`;
  const chevron = (up: boolean): string =>
    `<svg width="12" height="12" viewBox="0 0 12 12" fill="none" stroke="currentColor" stroke-width="1.4" ` +
    `stroke-linecap="round" stroke-linejoin="round"><path d="${up ? "M3 7.5 6 4.5 9 7.5" : "M3 4.5 6 7.5 9 4.5"}"/></svg>`;
  const el = <K extends keyof HTMLElementTagNameMap>(tag: K, cls?: string): HTMLElementTagNameMap[K] => {
    const e = document.createElement(tag);
    if (cls) e.className = cls;
    return e;
  };

  // Header row 1 (identity row): document title + save state + quick-access on the
  // left, mode/Inspector/Review controls + collapse chevron on the right. All the
  // document-state-dependent chrome lives HERE so nothing variable-width precedes the
  // tab strip below — File/Home stay put regardless of filename length or save state.
  const identRow = el("div", "cw-ident-row");
  // Header row 2: the tab strip alone. File is pinned at the true left edge.
  const tabsBar = el("div", "rib-tabs");
  // Tab buttons live in an inner scroll wrapper so they scroll horizontally on
  // overflow while the tab-overflow "⋯" stays pinned as a sibling of `.rib-tabs`.
  const tabScroll = el("div", "rib-tab-scroll");
  tabsBar.appendChild(tabScroll);
  // Mouse users on a narrow desktop: translate vertical wheel to horizontal scroll
  // (inert when the tabs fit). Auto-removed via the teardown signal.
  tabScroll.addEventListener(
    "wheel",
    (e) => {
      if (e.deltaY === 0 || tabScroll.scrollWidth <= tabScroll.clientWidth) return;
      e.preventDefault();
      tabScroll.scrollLeft += e.deltaY;
    },
    { passive: false, signal: teardown.signal },
  );
  const bodies = el("div", "rib-bodies");
  toolbar.append(identRow, tabsBar, bodies);
  const tabButtons = new Map<string, HTMLButtonElement>();
  const tabPanels = new Map<string, HTMLDivElement>();
  // By keyboard: Tab or, from the document, Alt+F10 comes here, the arrows go along a row and to
  // the one above or below, Tab goes past all of it, and Escape goes to the document.
  const reach = (root: HTMLElement): HTMLElement[] => [...root.querySelectorAll<HTMLElement>("button, select, input")].filter((b) => b.offsetParent && !(b as HTMLButtonElement).disabled);
  const entrance = (): HTMLElement | undefined => {
    const tabs = [...tabButtons.values()].filter((b) => b.offsetParent);
    // With few controls (`chrome: "minimal"`) there are no tabs.
    return tabs.find((b) => b.classList.contains("active")) ?? tabs[0] ?? reach(toolbar.querySelector<HTMLElement>(".cw-minibar") ?? toolbar)[0];
  };
  focusToolbar = () => (touchBar ? touchBar.focus() : entrance()?.focus());
  toolbar.setAttribute("role", "toolbar");
  toolbar.setAttribute("aria-label", say("ribbon.editingTools"));
  toolbar.setAttribute("aria-description", say("ribbon.howToUseTheKeys"));
  // One Tab stop. Set when it matters, as the tools come, go and are switched off all the time.
  window.addEventListener("keydown", (e) => {
    if (e.key !== "Tab") return;
    const stop = toolbar.contains(document.activeElement) ? document.activeElement : entrance();
    // And the rows that scroll, where the browser would stop once nothing in them is one.
    for (const b of toolbar.querySelectorAll<HTMLElement>("button, select, input, div")) b.tabIndex = b === stop ? 0 : -1;
  }, { capture: true, signal: teardown.signal });
  if (showToolbar) {
    const skip = el("button", "cw-btn cw-btn-primary cw-skip");
    skip.textContent = say("ribbon.skipToTheDocument");
    skip.addEventListener("click", () => editor.focus());
    toolbar.before(skip);
  }
  toolbar.addEventListener("keydown", (e) => {
    const from = e.target as HTMLElement;
    if (e.defaultPrevented || e.ctrlKey || e.metaKey || e.altKey) return;
    if (e.key === "Escape") {
      e.preventDefault();
      editor.focus();
      return;
    }
    const list = from instanceof HTMLSelectElement ? from : null;
    const along = e.key === "ArrowLeft" || e.key === "ArrowRight";
    if (from instanceof HTMLInputElement && !along) return; // the next size up or down
    let to: HTMLElement | undefined;
    if (list && (e.key === "ArrowDown" || e.key === "ArrowUp")) {
      e.preventDefault(); // it would take the next value at once, and leave for the text
      list.showPicker();
      return;
    }
    if (e.key === "ArrowDown" && tabsBar.contains(from)) {
      const id = [...tabButtons].find(([, b]) => b === from)?.[0];
      if (id) showTab(id); // also the active one: the ribbon may be folded up
      to = reach(bodies)[0];
    } else if (e.key === "ArrowUp" && tabsBar.contains(from)) to = reach(identRow)[0];
    else if (e.key === (bodies.contains(from) ? "ArrowUp" : "ArrowDown")) to = entrance();
    else if (along) {
      const row = reach([tabsBar, bodies].find((r) => r.contains(from)) ?? identRow);
      to = row[(row.indexOf(from) + (e.key === "ArrowRight" ? 1 : -1) + row.length) % row.length];
    } else return;
    e.preventDefault();
    to?.focus();
    if (to instanceof HTMLInputElement) to.select(); // so that what is typed takes its place
  }, { signal: teardown.signal });
  // Contextual tabs (Table / Picture / Shape Tools): hidden until their predicate
  // matches the current selection, then revealed — Word's contextual-tab model.
  // Replaces a permanent Table tab + a graveyard of always-disabled shape/image
  // buttons on Insert (critique C5). Evaluated in syncToolbar.
  const contextualTabs: { btn: HTMLButtonElement; pred: (f: CurrentFormat) => boolean }[] = [];
  /** Hidden from someone who may only comment, as in `.cw-commenter`. */
  const EDITING_TABS = new Set(["home", "insert", "layout", "references", "mailings", "table", "picture", "shape"]);
  const showTab = (id: string): void => {
    if (access === "comment" && EDITING_TABS.has(id)) id = "review";
    for (const [tid, b] of tabButtons) {
      b.classList.toggle("active", tid === id);
      b.setAttribute("aria-expanded", String(tid === id));
    }
    for (const [tid, p] of tabPanels) p.classList.toggle("active", tid === id);
    setCollapsed(false); // clicking a tab re-pins a collapsed ribbon (Word)
  };
  const tab = (id: string, label: string, kind?: "file", contextual?: (f: CurrentFormat) => boolean): HTMLDivElement => {
    const t = el("button", "rib-tab" + (kind === "file" ? " file" : "") + (contextual ? " rib-tab-ctx" : ""));
    t.textContent = label;
    t.dataset["ribbonTab"] = id;
    t.addEventListener("click", () => showTab(id));
    tabButtons.set(id, t);
    if (contextual) {
      t.style.display = "none"; // revealed by syncToolbar when the predicate matches
      contextualTabs.push({ btn: t, pred: contextual });
    }
    tabScroll.appendChild(t);
    const p = el("div", "rib-panel");
    p.dataset["tab"] = id;
    p.dataset["ribbonPanel"] = id;
    tabPanels.set(id, p);
    bodies.appendChild(p);
    ribTabsById.set(id, { btn: t, panel: p });
    curTabId = id;
    return p;
  };

  // What doesn't fit beside the others is under one button with the name of its group, from the
  // right, as in Word. A narrower editor has one row that scrolls instead (`compact`).
  let openGroup: HTMLElement | null = null;
  const closeGroup = (): void => {
    openGroup?.classList.remove("open");
    openGroup?.querySelector(":scope > .rib-fold")?.setAttribute("aria-expanded", "false");
    openGroup = null;
  };
  const foldGroups = (): void => {
    closeGroup();
    const panel = bodies.querySelector<HTMLElement>(".rib-panel.active");
    if (!panel?.clientWidth) return;
    const groups = [...panel.querySelectorAll<HTMLElement>(":scope > .rib-group")];
    for (const g of groups) g.classList.remove("folded");
    if (getComputedStyle(panel).overflowX !== "visible") return; // it scrolls
    for (const g of groups.reverse()) {
      if (panel.scrollWidth <= panel.clientWidth) return;
      if (reach(g).length < 2) continue; // no narrower with a button of its own
      if (!g.querySelector(":scope > .rib-fold")) g.append(foldButton(g));
      g.classList.add("folded");
    }
  };
  const foldButton = (g: HTMLElement): HTMLButtonElement => {
    const name = g.querySelector(".rib-label")!.textContent ?? "";
    const b = el("button", "rib-btn rib-big rib-fold");
    const cap = el("span", "big-cap");
    cap.textContent = name;
    cap.insertAdjacentHTML("beforeend", CARET);
    b.innerHTML = g.querySelector("svg:not(.caret)")?.outerHTML ?? "";
    b.append(cap);
    b.title = name;
    b.setAttribute("aria-expanded", "false");
    b.addEventListener("mousedown", (e) => e.preventDefault()); // the document keeps the focus
    b.addEventListener("click", (e) => {
      const again = openGroup === g;
      closeGroup();
      if (again) return;
      openGroup = g;
      g.classList.add("open");
      b.setAttribute("aria-expanded", "true");
      const content = g.querySelector<HTMLElement>(":scope > :is(.rib-controls, .rib-rows)")!;
      content.style.right = "";
      if (content.getBoundingClientRect().right > bodies.getBoundingClientRect().right) content.style.right = "0";
      if (e.detail === 0) reach(content)[0]?.focus(); // by keyboard
    });
    return b;
  };
  // It closes with a choice, a click beside it or Escape. A menu that opens from it stays.
  bodies.addEventListener("click", (e) => {
    const b = (e.target as Element).closest("button");
    if (openGroup && b && !b.classList.contains("rib-fold") && !b.querySelector(".caret")) closeGroup();
  });
  for (const type of ["mousedown", "focusin"] as const) {
    document.addEventListener(type, (e) => {
      const at = e.target as Element;
      if (openGroup && !openGroup.contains(at) && !(type === "focusin" && at.closest(".cw-menu, .cw-pop, .cw-app"))) closeGroup();
    }, { capture: true, signal: teardown.signal });
  }
  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape") closeGroup();
  }, { signal: teardown.signal });

  // `controls` is the container the btn/select helpers append into; group() and
  // row() retarget it as the ribbon is built.
  let controls: HTMLElement = el("div");
  // Begin a group: derive its namespaced id, register it, and make it current so
  // subsequent item helpers register under it. `container` is where custom-added
  // buttons land (the group's controls, or the last row for two-row groups).
  const beginGroup = (panel: HTMLElement, label: Label, container: HTMLElement, groupEl: HTMLElement, feature?: Feature): void => {
    curFeature = feature;
    const tabId = (panel as HTMLElement).dataset["ribbonPanel"] ?? curTabId;
    curGroupId = ribUniqueId(`${tabId}.${ribSlug(inEnglish(label))}`, ribGroupsById);
    groupEl.dataset["ribbonGroup"] = curGroupId;
    ribGroupsById.set(curGroupId, { tabId, groupEl, container });
  };
  /** All that is put into it belongs to `feature`. */
  const group = (panel: HTMLElement, label: Label, feature?: Feature): void => {
    const g = el("div", "rib-group");
    controls = el("div", "rib-controls");
    const l = el("div", "rib-label");
    l.textContent = say(label);
    g.append(controls, l);
    panel.appendChild(g);
    beginGroup(panel, label, controls, g, feature);
  };
  /** A group whose controls stack in two rows (Font, Paragraph). Returns a
   *  `row()` that opens a fresh row and points the helpers at it. */
  const groupRows = (panel: HTMLElement, label: Label): (() => void) => {
    const g = el("div", "rib-group");
    const rows = el("div", "rib-rows");
    const l = el("div", "rib-label");
    l.textContent = say(label);
    g.append(rows, l);
    panel.appendChild(g);
    beginGroup(panel, label, rows, g);
    const gid = curGroupId;
    return () => {
      controls = el("div", "rib-row");
      rows.appendChild(controls);
      const gnode = ribGroupsById.get(gid);
      if (gnode) gnode.container = controls; // custom adds land in the last row
    };
  };
  const sep = (): void => {
    const d = el("div");
    d.style.cssText = "width:1px;height:18px;background:#e1dfdd;margin:0 3px;flex:0 0 auto;";
    controls.appendChild(d);
    ribRegister(d, "sep");
  };

  const btn = (icon: string, label: Label, onClick: () => void, caret = false): HTMLButtonElement => {
    const title = say(label);
    const b = el("button", "rib-btn");
    b.innerHTML = icon + (caret ? CARET : "");
    b.title = title;
    b.setAttribute("aria-label", title); // explicit, unique accessible name (C6/A2)
    b.addEventListener("mousedown", (e) => e.preventDefault()); // keep IME-proxy focus
    b.addEventListener("click", onClick);
    controls.appendChild(b);
    ribRegister(b, inEnglish(label));
    return b;
  };
  /** Letter buttons (B, I, U, x²…) — Word renders these as styled text. */
  const txtBtn = (shown: string, label: Label, onClick: () => void, style = "", caret = false): HTMLButtonElement => {
    const title = say(label);
    const b = el("button", "rib-btn");
    b.title = title;
    // The visible glyph ("A", "AB", "LTR"…) is decorative — the accessible name
    // is the descriptive title, so no two buttons announce as the same "A" (C6).
    b.setAttribute("aria-label", title);
    const s = el("span");
    s.setAttribute("aria-hidden", "true");
    s.textContent = shown;
    if (style) s.style.cssText = style;
    b.appendChild(s);
    if (caret) b.insertAdjacentHTML("beforeend", CARET);
    b.addEventListener("mousedown", (e) => e.preventDefault());
    b.addEventListener("click", onClick);
    controls.appendChild(b);
    ribRegister(b, inEnglish(label));
    return b;
  };
  /** Large Paste-style button: icon over a caption (with optional caret). */
  const bigBtn = (icon: string, caption: Label, label: Label, onClick: () => void, caret = false): HTMLButtonElement => {
    const title = say(label);
    const b = el("button", "rib-btn rib-big");
    b.title = title;
    b.setAttribute("aria-label", title); // unique accessible name (C6/A2)
    b.innerHTML = icon + `<span class="big-cap"></span>`;
    b.lastElementChild!.append(...say(caption).split("\n").flatMap((line, i) => (i > 0 ? [el("br"), line] : [line])));
    if (caret) b.lastElementChild!.insertAdjacentHTML("beforeend", CARET);
    b.addEventListener("mousedown", (e) => e.preventDefault());
    b.addEventListener("click", onClick);
    controls.appendChild(b);
    ribRegister(b, inEnglish(label));
    return b;
  };
  // Formatting-marks toggle — surfaced in both Home (Paragraph) and View, so the
  // buttons share one state and reflect it in lockstep (like Word's ¶ button).
  const marksBtns: HTMLButtonElement[] = [];
  const marksToggleBtn = (): HTMLButtonElement => {
    const b = btn(ICONS.marks, "ribbon.formattingMarks", () => {
      showFormattingMarks = !showFormattingMarks;
      editor.setShowFormattingMarks(showFormattingMarks);
      for (const m of marksBtns) m.classList.toggle("active", showFormattingMarks);
    });
    b.classList.toggle("active", showFormattingMarks);
    marksBtns.push(b);
    return b;
  };
  const select = (label: Label, width: number): HTMLSelectElement => {
    const s = el("select");
    s.title = say(label);
    s.style.width = `${width}px`;
    s.addEventListener("mousedown", (e) => e.stopPropagation());
    controls.appendChild(s);
    ribRegister(s, inEnglish(label));
    return s;
  };
  const opt = (s: HTMLSelectElement, value: string, label: string): void => {
    const o = el("option");
    o.value = value;
    o.textContent = label;
    s.appendChild(o);
  };

  // Toggle buttons paint a pressed state from the caret's format (Word). Each
  // registers a predicate; syncToolbar re-evaluates them on every change.
  const toggleButtons: { el: HTMLButtonElement; active: (f: CurrentFormat) => boolean }[] = [];
  const toggle = (b: HTMLButtonElement, active: (f: CurrentFormat) => boolean): HTMLButtonElement => {
    toggleButtons.push({ el: b, active });
    return b;
  };

  // Context-gated buttons: a button is disabled (greyed) when its predicate is
  // false for the caret's context — e.g. image buttons need a selected image, so
  // they don't silently no-op when the caret is in a paragraph. syncToolbar
  // re-evaluates these on every change.
  const enableButtons: { el: HTMLButtonElement; enabled: (f: CurrentFormat) => boolean; title: string; hint?: string }[] = [];
  const enable = (b: HTMLButtonElement, enabled: (f: CurrentFormat) => boolean, hint?: string): HTMLButtonElement => {
    enableButtons.push({ el: b, enabled, title: b.title, ...(hint !== undefined ? { hint } : {}) });
    return b;
  };

  // ---- ribbon customization model (stable ids for customizeRibbon) --------
  // Every built-in tab/group/control registers under an auto-derived, namespaced
  // id ("home", "home.font", "home.font.bold") — slugged from its tooltip/label
  // and de-duped within a group. The `customizeRibbon` hook reorders/removes
  // these by id and adds custom tabs/groups/buttons. `controls`/`curGroupId` are
  // set by group()/row(); item helpers call ribRegister as they append.
  let curTabId = "";
  let curGroupId = "";
  let curFeature: Feature | undefined;
  const ribTabsById = new Map<string, { btn: HTMLButtonElement; panel: HTMLDivElement }>();
  const ribGroupsById = new Map<string, { tabId: string; groupEl: HTMLElement; container: HTMLElement }>();
  const ribItemsById = new Map<string, { groupId: string; el: HTMLElement; feature?: Feature | undefined; stays?: () => boolean }>();
  const ribSlug = (s: string): string =>
    s.toLowerCase().replace(/\([^)]*\)/g, " ").replace(/[^a-z0-9]+/g, "-").replace(/^-+|-+$/g, "").slice(0, 40) || "item";
  const ribUniqueId = (root: string, taken: { has: (k: string) => boolean }): string => {
    let id = root;
    for (let n = 2; taken.has(id); n++) id = `${root}-${n}`;
    return id;
  };
  const ribRegister = (element: HTMLElement, base: string): HTMLElement => {
    if (!curGroupId) return element; // defensive: only ribbon controls register
    const id = ribUniqueId(`${curGroupId}.${ribSlug(base)}`, ribItemsById);
    element.dataset["ribbonItem"] = id;
    ribItemsById.set(id, { groupId: curGroupId, el: element, feature: curFeature });
    return element;
  };
  /** A button of its own that belongs to a feature, in a group that doesn't. While `stays` says
   *  so, it is there without the feature too. */
  const featured = (feature: Feature, b: HTMLButtonElement, stays?: () => boolean): HTMLButtonElement => {
    Object.assign(ribItemsById.get(b.dataset["ribbonItem"]!)!, { feature, ...(stays ? { stays } : {}) });
    return b;
  };
  const isLeftOut = ({ feature, stays }: { feature?: Feature | undefined; stays?: () => boolean }): boolean =>
    feature !== undefined && !features.on(feature) && !stays?.();
  // Hides what the host leaves out, then the groups and tabs that have nothing else in them.
  showFeatures = (): void => {
    const hide = (el: HTMLElement, off: boolean): void => void el.classList.toggle("cw-off", off);
    const allOff = (els: Iterable<Element>): boolean => {
      const list = [...els];
      return list.length > 0 && list.every((e) => e.classList.contains("cw-off"));
    };
    for (const item of ribItemsById.values()) hide(item.el, isLeftOut(item));
    for (const { groupEl } of ribGroupsById.values()) hide(groupEl, allOff(groupEl.querySelectorAll("[data-ribbon-item]")));
    for (const { btn: b, panel } of ribTabsById.values()) {
      const off = allOff(panel.querySelectorAll(":scope > .rib-group"));
      hide(b, off);
      hide(panel, off);
    }
    const collapsed = toolbar.classList.contains("collapsed");
    if (tabsBar.querySelector(".rib-tab.active.cw-off")) showTab("home");
    setCollapsed(collapsed);
    applyResponsive(shell.root.getBoundingClientRect().width);
    touchBar?.render();
  };

  /** What was pressed: a tool of the ribbon that isn't shown has one that stands in for it. */
  const shownOf = (tool: HTMLElement): HTMLElement => (tool.offsetParent ? tool : touchBar?.standIn() ?? tool);
  // ---- anchored popovers (palettes, menus, pickers, dialogs) --------------
  let activePop: HTMLElement | null = null;
  const closePop = (): void => {
    if (!activePop) return;
    surfaces.focusText(activePop);
    activePop.remove();
    activePop = null;
    document.removeEventListener("mousedown", onDocDown, true);
    document.removeEventListener("keydown", onPopKey, true);
  };
  const onDocDown = (e: MouseEvent): void => {
    if (activePop && !activePop.contains(e.target as Node)) closePop();
  };
  const onPopKey = (e: KeyboardEvent): void => {
    if (e.key === "Escape") {
      closePop();
      if (!touchBar?.isInTheWay()) editor.focus();
    }
  };
  /** Open `content` in a popover anchored under `anchor`, clamped on-screen. */
  const openPop = (anchor: PopoverAnchor, content: HTMLElement): HTMLElement => {
    closePop();
    const pop = el("div", "cw-pop");
    pop.addEventListener("mousedown", (e) => e.preventDefault()); // keep editor focus
    pop.appendChild(content);
    markLanguage(pop);
    if (touchBar) putAbove(pop, shell.root, 40);
    else document.body.appendChild(pop);
    const b = anchor instanceof HTMLElement ? shownOf(anchor).getBoundingClientRect() : anchor;
    const aTop = b.top;
    const aBottom = "bottom" in b ? b.bottom : b.top + b.height;
    pop.style.left = `${Math.round(b.left)}px`;
    pop.style.top = `${Math.round(aBottom + 3)}px`;
    const pr = pop.getBoundingClientRect();
    if (pr.right > window.innerWidth - 6) pop.style.left = `${Math.round(window.innerWidth - pr.width - 6)}px`;
    if (touchBar) {
      // A phone's keyboard may be over the rest.
      const { top, maxHeight } = placeForList(pr.height, { top: aTop, bottom: aBottom }, seenOfWindow());
      Object.assign(pop.style, { top: `${top}px`, maxHeight: `${maxHeight}px`, overflowY: "auto", boxSizing: "border-box" });
      pop.addEventListener("click", () => activePop !== pop && touchBar?.chosen());
    } else if (pr.bottom > window.innerHeight - 6) pop.style.top = `${Math.round(aTop - pr.height - 3)}px`;
    if (touchBar) {
      const zero = zeroOf(pop);
      for (const side of ["left", "top"] as const) if (zero[side]) pop.style[side] = `${parseFloat(pop.style[side]) - zero[side]}px`;
    }
    activePop = pop;
    if (pressedByKey()) pop.querySelector<HTMLElement>("button, input, select, [tabindex='0']")?.focus();
    setTimeout(() => {
      document.addEventListener("mousedown", onDocDown, true);
      document.addEventListener("keydown", onPopKey, true);
    }, 0);
    return pop;
  };
  /** The rows of a menu; `current` ticks the one that is in use. */
  const menu = (items: { label: string; current?: boolean; onClick: () => void }[]): MenuEntry[] =>
    items.map(({ current, ...it }) => ({ kind: "item", ...it, ...(current ? { shortcut: "✓" } : {}) }));
  const menuUnder = (from: HTMLElement, entries: MenuEntry[]): void => {
    const b = shownOf(from);
    const r = b.offsetParent ? b.getBoundingClientRect() : editor.getSelectionAnchorRect(); // hidden: the command palette
    showContextMenu(r?.left ?? 120, (r ? r.top + r.height : 90) + 2, entries, {
      focus: pressedByKey() || b.contains(document.activeElement), // by key, but it had to load first
      onClose: (menu, isChosen) => {
        surfaces.focusText(menu);
        if (isChosen) touchBar?.chosen();
      },
      isTouch: !!touchBar,
      over: touchBar ? shell.root : undefined,
      from: touchBar && r ? { top: r.top, bottom: r.top + r.height } : undefined,
    });
  };

  // Word colour palette: greys, then a standard-colour row set.
  const PALETTE = [
    "#000000", "#444444", "#666666", "#999999", "#cccccc", "#ffffff",
    "#c00000", "#ff0000", "#ffc000", "#ffff00", "#92d050", "#00b050",
    "#00b0f0", "#0070c0", "#002060", "#7030a0", "#e84393", "#a0522d",
  ];
  // Theme colours (issue #244, D1): the default Office theme slots
  // (bg1/tx1/bg2/tx2 + accent1..6). NOTE: these are the Office DEFAULT theme, not
  // (yet) the imported document's own a:clrScheme — surfacing the loaded doc's real
  // theme palette needs runtime plumbing and is deferred; this gives Word-parity
  // theme swatches for the common (default-theme) case.
  const THEME_COLORS = [
    "#ffffff", "#000000", "#e7e6e6", "#44546a", "#4472c4", "#ed7d31",
    "#a5a5a5", "#ffc000", "#5b9bd5", "#70ad47",
  ];
  // Per-editor "recently used colours", persisted (localStorage) and shared by every
  // colour picker (fill, outline, font colour, highlight) via `colorPopover`.
  const COLOR_RECENT_KEY = "cw-color-recent";
  const recordColor = (c: string): void => { pushRecent(COLOR_RECENT_KEY, c.toLowerCase(), 10); };

  // One shared native colour picker, reused for "More colours…". We apply on
  // `change` only (not `input`) so a drag is one undo step.
  const colorPicker = el("input");
  colorPicker.type = "color";
  colorPicker.style.cssText = "position:fixed;left:-9999px;width:0;height:0;";
  document.body.appendChild(colorPicker);
  detachables.push(colorPicker);
  const pickColor = (initial: string, onPick: (c: string) => void): void => {
    colorPicker.value = initial;
    colorPicker.oninput = null;
    colorPicker.onchange = () => onPick(colorPicker.value);
    colorPicker.click();
  };
  /** Makes `cells` one stop for Tab: the arrows go along them, Home and End to the ends. */
  const arrowKeys = (all: HTMLElement[], cols: number): void => {
    let cells = all;
    const go = (i: number): void => {
      const j = Math.max(0, Math.min(cells.length - 1, i));
      for (const c of all) c.tabIndex = c === cells[j] ? 0 : -1;
      cells[j]!.focus();
    };
    all.forEach((c, first) => {
      c.tabIndex = first === 0 ? 0 : -1;
      c.addEventListener("keydown", (ev: KeyboardEvent) => {
        cells = all.filter((x) => x.offsetParent); // some can be hidden
        const i = cells.indexOf(c);
        switch (ev.key) {
          case "ArrowRight": go(i + 1); break;
          case "ArrowLeft": go(i - 1); break;
          case "ArrowDown": go(i + cols); break;
          case "ArrowUp": go(i - cols); break;
          case "Home": go(0); break;
          case "End": go(cells.length - 1); break;
          case "Enter": case " ": c.click(); break;
          default: return; // let other keys (Escape, Tab) bubble to the popover
        }
        ev.preventDefault();
      });
    });
  };
  /** A swatch grid over `colors`; each click closes the popover then calls `pick`. */
  const swatchGrid = (colors: string[], pick: (c: string) => void): HTMLElement => {
    const grid = el("div", "cw-swatches");
    for (const c of colors) {
      const s = el("button");
      s.style.background = c;
      s.title = c;
      s.setAttribute("aria-label", colourName(c));
      s.addEventListener("click", () => {
        closePop();
        pick(c);
      });
      grid.appendChild(s);
    }
    arrowKeys([...grid.children] as HTMLElement[], 6);
    return grid;
  };
  /** Append a labelled swatch row (theme / recent colours) to `wrap`. */
  const swatchSection = (wrap: HTMLElement, title: string, colors: string[], pick: (c: string) => void): void => {
    const head = el("div", "cw-grid-cat");
    head.textContent = title;
    wrap.append(head, swatchGrid(colors, pick));
  };
  /** Colour palette popover: main swatch grid + Theme + Recent rows + an optional
   *  clear row + "More…". Every pick is recorded into the shared recent-colours list
   *  (issue #244, D1), so the row grows across all colour surfaces. */
  const colorPopover = (
    anchor: PopoverAnchor,
    last: string,
    clearLabel: string | null,
    onPick: (c: string) => void,
    onClear: (() => void) | null,
  ): void => {
    const pick = (c: string): void => { recordColor(c); onPick(c); };
    const wrap = el("div");
    wrap.appendChild(swatchGrid(PALETTE, pick));
    swatchSection(wrap, say("ribbon.themeColours"), THEME_COLORS, pick);
    const recent = readRecent(COLOR_RECENT_KEY, 10);
    if (recent.length) swatchSection(wrap, say("ribbon.recentColours"), recent, pick);
    if (clearLabel && onClear) {
      const clear = el("button", "pop-action");
      clear.textContent = clearLabel;
      clear.addEventListener("click", () => {
        closePop();
        onClear();
      });
      wrap.appendChild(clear);
    }
    const more = el("button", "pop-action");
    more.textContent = say("ribbon.moreColours");
    more.addEventListener("click", () => {
      closePop();
      pickColor(last, pick);
    });
    wrap.appendChild(more);
    openPop(anchor, wrap);
  };

  // --- drawing-shape fill / outline pickers (both surfaces share these) --------
  const SHAPE_STROKE_WIDTHS = [0.5, 1, 1.5, 2, 3, 4.5, 6];
  const SHAPE_DASHES: { dash: ShapeDash; name: string }[] = [
    { dash: "solid", name: say("ribbon.solid") },
    { dash: "dash", name: say("ribbon.dash") },
    { dash: "dot", name: say("ribbon.dot") },
    { dash: "dashDot", name: say("ribbon.dashDot") },
    { dash: "lgDash", name: say("ribbon.longDash") },
  ];
  const dispatchShape = (id: string, patch: Parameters<typeof setShapeProps>[1]): void => {
    editor.dispatch(setShapeProps(id, patch));
    editor.focus();
  };
  /** Fill picker for the selected shape — the shared colour popover + a "No fill"
   *  row (reuses the exact picker font-colour / highlight use). */
  shapeFillPopover = (anchor: PopoverAnchor): void => {
    const id = editor.getSelectedObject();
    const shape = editor.getSelectedShape();
    if (!id || !shape) return;
    const last = shape.fill && "color" in shape.fill ? shape.fill.color : "#bcd6ef";
    colorPopover(
      anchor,
      last,
      say("ribbon.noFill"),
      (c) => dispatchShape(id, { fill: { color: c } }),
      () => dispatchShape(id, { fill: { none: true } }),
    );
  };
  /** Outline picker for the selected shape: colour swatches + width + dash selectors
   *  + a "No outline" row. Each control keeps the shape's other outline facets. */
  shapeOutlinePopover = (anchor: PopoverAnchor): void => {
    const id = editor.getSelectedObject();
    const shape = editor.getSelectedShape();
    if (!id || !shape) return;
    // The concrete outline the controls edit (defaults when the shape has none).
    const cur = shape.stroke && "color" in shape.stroke ? shape.stroke : null;
    const base = (): { color: string; widthPt: number; dash?: ShapeDash } => ({
      color: cur?.color ?? "#41719c",
      widthPt: cur?.widthPt ?? 1,
      ...(cur?.dash ? { dash: cur.dash } : {}),
    });
    const wrap = el("div");
    const pickStroke = (c: string): void => { recordColor(c); dispatchShape(id, { stroke: { ...base(), color: c } }); };
    wrap.appendChild(swatchGrid(PALETTE, pickStroke));
    swatchSection(wrap, say("ribbon.themeColours"), THEME_COLORS, pickStroke);
    const recentOutline = readRecent(COLOR_RECENT_KEY, 10);
    if (recentOutline.length) swatchSection(wrap, say("ribbon.recentColours"), recentOutline, pickStroke);
    // Width + dash rows: a labelled <select> each, applied on change. Styled via the
    // popover's own class system (.cw-pop .pop-row) so they match the swatch grid (D2).
    const mkRow = (labelText: string, sel: HTMLSelectElement): void => {
      const row = el("div", "pop-row");
      const lab = el("span", "pop-row-label");
      lab.textContent = labelText;
      row.append(lab, sel);
      wrap.appendChild(row);
    };
    const widthSel = el("select");
    for (const w of SHAPE_STROKE_WIDTHS) {
      const o = el("option");
      o.value = String(w);
      o.textContent = say("ribbon.pt", { n: w });
      if (Math.abs(w - (cur?.widthPt ?? 1)) < 1e-6) o.selected = true;
      widthSel.appendChild(o);
    }
    widthSel.addEventListener("change", () => {
      dispatchShape(id, { stroke: { ...base(), widthPt: Number(widthSel.value) } });
    });
    mkRow(say("ribbon.width"), widthSel);
    const dashSel = el("select");
    for (const d of SHAPE_DASHES) {
      const o = el("option");
      o.value = d.dash;
      o.textContent = d.name;
      if ((cur?.dash ?? "solid") === d.dash) o.selected = true;
      dashSel.appendChild(o);
    }
    dashSel.addEventListener("change", () => {
      const b = base();
      const dash = dashSel.value as ShapeDash;
      dispatchShape(id, { stroke: dash === "solid" ? { color: b.color, widthPt: b.widthPt } : { color: b.color, widthPt: b.widthPt, dash } });
    });
    mkRow(say("ribbon.dashes"), dashSel);
    const none = el("button", "pop-action");
    none.textContent = say("ribbon.noOutline");
    none.addEventListener("click", () => {
      closePop();
      dispatchShape(id, { stroke: { none: true } });
    });
    wrap.appendChild(none);
    const more = el("button", "pop-action");
    more.textContent = say("ribbon.moreColours");
    more.addEventListener("click", () => {
      closePop();
      pickColor(base().color, pickStroke);
    });
    wrap.appendChild(more);
    openPop(anchor, wrap);
  };
  /** Word's split colour button: the face applies the last colour, the caret
   *  opens a palette popover. `clearLabel`/`onClear` add a "No Color"/"Automatic"
   *  row; `active` wires the face into the pressed-state sync (highlight toggles). */
  const swatch = (cfg: {
    face: string;
    initial: string;
    label: Label;
    apply: (color: string) => void;
    clearLabel?: string;
    onClear?: () => void;
    active?: (f: CurrentFormat) => boolean;
  }): void => {
    const title = say(cfg.label);
    let last = cfg.initial;
    const wrap = el("div");
    wrap.style.cssText = "display:flex;align-items:stretch;";
    const main = el("button", "rib-btn rib-swatch");
    main.title = title;
    main.setAttribute("aria-label", title); // not the bare "A"/highlight glyph (C6)
    main.innerHTML = `<span class="row" aria-hidden="true">${cfg.face}</span><span class="bar" style="background:${last}"></span>`;
    const bar = main.querySelector(".bar") as HTMLElement;
    main.addEventListener("mousedown", (e) => e.preventDefault());
    main.addEventListener("click", () => {
      cfg.apply(last);
      editor.focus();
    });
    const more = el("button", "rib-btn");
    more.title = say("ribbon.chooseColour", { what: title });
    more.setAttribute("aria-label", more.title);
    more.style.cssText = "min-width:14px;padding:0;";
    more.innerHTML = CARET;
    more.addEventListener("mousedown", (e) => e.preventDefault());
    const pick = (c: string): void => {
      last = c;
      bar.style.background = c;
      cfg.apply(c);
      editor.focus();
    };
    more.addEventListener("click", () =>
      colorPopover(more, last, cfg.clearLabel ?? null, pick, cfg.onClear ? () => {
        cfg.onClear!();
        editor.focus();
      } : null),
    );
    wrap.append(main, more);
    controls.appendChild(wrap);
    ribRegister(wrap, inEnglish(cfg.label));
    if (cfg.active) toggleButtons.push({ el: main, active: cfg.active });
  };

  /** A list button split like Word's: the icon toggles the default list; the
   *  caret opens a style picker (bullet glyphs / number formats). The picker
   *  rows carry a marker preview in their label. */
  const listSplit = (
    icon: string,
    label: Label,
    faceCmd: () => Command,
    active: (f: CurrentFormat) => boolean,
    styles: { label: string; cmd: () => Command }[],
  ): void => {
    const title = say(label);
    const wrap = el("div");
    wrap.style.cssText = "display:flex;align-items:stretch;";
    const main = el("button", "rib-btn");
    main.title = title;
    main.setAttribute("aria-label", title);
    main.innerHTML = icon;
    main.addEventListener("mousedown", (e) => e.preventDefault());
    main.addEventListener("click", () => {
      editor.dispatch(faceCmd());
      editor.focus();
    });
    toggleButtons.push({ el: main, active });
    const more = el("button", "rib-btn");
    more.title = say("ribbon.chooseStyle", { what: title });
    more.setAttribute("aria-label", more.title);
    more.style.cssText = "min-width:14px;padding:0;";
    more.innerHTML = CARET;
    more.addEventListener("mousedown", (e) => e.preventDefault());
    more.addEventListener("click", () =>
      menuUnder(
        more,
        menu(
          styles.map((s) => ({
            label: s.label,
            onClick: () => {
              editor.dispatch(s.cmd());
              editor.focus();
            },
          })),
        ),
      ),
    );
    wrap.append(main, more);
    controls.appendChild(wrap);
    ribRegister(wrap, inEnglish(label));
  };

  /** Word's table-size grid: hover to size, click to insert. */
  const tableGridPopover = (anchor: HTMLElement): void => {
    const ROWS = 8;
    // A finger needs larger ones, and a phone has room for fewer.
    const COLS = touchBar ? Math.min(10, Math.floor((window.innerWidth - 26) / 45)) : 10;
    const wrap = el("div");
    const grid = el("div", touchBar ? "cw-grid cw-grid-large" : "cw-grid");
    grid.style.gridTemplateColumns = `repeat(${COLS}, ${touchBar ? 44 : 15}px)`;
    const label = el("div", "cw-grid-label");
    label.textContent = say("ribbon.insertTable");
    const cells: HTMLElement[][] = [];
    const highlight = (R: number, C: number): void => {
      for (let r = 0; r < ROWS; r++)
        for (let c = 0; c < COLS; c++) cells[r]![c]!.classList.toggle("on", r <= R && c <= C);
    };
    for (let r = 0; r < ROWS; r++) {
      const row: HTMLElement[] = [];
      for (let c = 0; c < COLS; c++) {
        const cell = el("div", "cell");
        const size = say("ribbon.tableOf", { columns: c + 1, rows: r + 1 });
        cell.setAttribute("role", "button");
        cell.setAttribute("aria-label", size);
        const show = (): void => {
          highlight(r, c);
          label.textContent = size;
        };
        cell.addEventListener("mouseenter", show);
        cell.addEventListener("focus", show);
        cell.addEventListener("click", () => {
          closePop();
          editor.dispatch(insertTable(r + 1, c + 1));
          editor.focus();
        });
        row.push(cell);
        grid.appendChild(cell);
      }
      cells.push(row);
    }
    arrowKeys(cells.flat(), COLS);
    wrap.append(grid, label);
    openPop(anchor, wrap);
  };

  /** Shapes gallery: a preset picker that inserts the chosen shape at the caret.
   *  Mirrors the table grid picker's popover pattern. */
  const shapesPopover = (anchor: HTMLElement): void => {
    const wrap = el("div");
    const COLS = 4;
    const label = el("div", "cw-grid-label");
    label.textContent = say("ribbon.insertShape");
    // Every gallery item keyed by a stable id (preset name, or "textbox" for the
    // special text-box entry). Categories reference these ids, and the "recently
    // used" row rebuilds cells from them (issue #244, A3). The Text Box entry seeds
    // an editable body + enters editing (issue #235); presets select+reveal (A1).
    const items: Record<string, { icon: string; name: string; insert: () => void }> = {
      line: { icon: ICONS.shapeLine, name: say("shapes.line"), insert: () => editor.insertShape("line") },
      rect: { icon: ICONS.shapeRect, name: say("shapes.rectangle"), insert: () => editor.insertShape("rect") },
      roundRect: { icon: ICONS.shapeRoundRect, name: say("shapes.roundedRectangle"), insert: () => editor.insertShape("roundRect") },
      ellipse: { icon: ICONS.shapeEllipse, name: say("shapes.ellipse"), insert: () => editor.insertShape("ellipse") },
      triangle: { icon: ICONS.shapeTriangle, name: say("shapes.triangle"), insert: () => editor.insertShape("triangle") },
      diamond: { icon: ICONS.shapeDiamond, name: say("shapes.diamond"), insert: () => editor.insertShape("diamond") },
      pentagon: { icon: ICONS.shapePentagon, name: say("shapes.pentagon"), insert: () => editor.insertShape("pentagon") },
      hexagon: { icon: ICONS.shapeHexagon, name: say("shapes.hexagon"), insert: () => editor.insertShape("hexagon") },
      star5: { icon: ICONS.shapeStar5, name: say("ribbon.star"), insert: () => editor.insertShape("star5") },
      parallelogram: { icon: ICONS.shapeParallelogram, name: say("shapes.parallelogram"), insert: () => editor.insertShape("parallelogram") },
      trapezoid: { icon: ICONS.shapeTrapezoid, name: say("shapes.trapezoid"), insert: () => editor.insertShape("trapezoid") },
      textbox: { icon: ICONS.shapeTextBox, name: say("shapes.textBox"), insert: () => editor.insertTextBox() },
      rightArrow: { icon: ICONS.shapeRightArrow, name: say("shapes.rightArrow"), insert: () => editor.insertShape("rightArrow") },
      leftArrow: { icon: ICONS.shapeLeftArrow, name: say("shapes.leftArrow"), insert: () => editor.insertShape("leftArrow") },
      upArrow: { icon: ICONS.shapeUpArrow, name: say("shapes.upArrow"), insert: () => editor.insertShape("upArrow") },
      downArrow: { icon: ICONS.shapeDownArrow, name: say("shapes.downArrow"), insert: () => editor.insertShape("downArrow") },
    };
    // Word/PowerPoint-style category grouping so the widened set stays scannable.
    const categories: { title: string; ids: string[] }[] = [
      { title: say("ribbon.lines"), ids: ["line"] },
      { title: say("ribbon.basicShapes"), ids: ["rect", "roundRect", "ellipse", "triangle", "diamond", "pentagon", "hexagon", "star5", "parallelogram", "trapezoid", "textbox"] },
      { title: say("ribbon.blockArrows"), ids: ["rightArrow", "leftArrow", "upArrow", "downArrow"] },
    ];
    const RECENT_KEY = "cw-shape-recent";
    // Keyboard-operable gallery (E1): every cell across every section is a
    // role="button", and the whole gallery is a single Tab stop.
    const cellEls: HTMLElement[] = [];
    const buildCell = (id: string): HTMLElement => {
      const it = items[id]!;
      const c = el("div", "cell");
      c.style.width = "28px";
      c.style.height = "28px";
      c.innerHTML = it.icon;
      c.title = it.name;
      c.setAttribute("role", "button");
      c.setAttribute("aria-label", it.name);
      const show = (): void => { label.textContent = it.name; };
      c.addEventListener("mouseenter", show);
      c.addEventListener("focus", show);
      c.addEventListener("click", () => { pushRecent(RECENT_KEY, id, 8); closePop(); it.insert(); });
      cellEls.push(c);
      return c;
    };
    const section = (title: string, ids: string[]): void => {
      const head = el("div", "cw-grid-cat");
      head.textContent = title;
      const grid = el("div", touchBar ? "cw-grid cw-grid-large" : "cw-grid");
      grid.setAttribute("role", "group");
      grid.setAttribute("aria-label", title);
      grid.style.gridTemplateColumns = `repeat(${COLS}, ${touchBar ? 44 : 28}px)`;
      for (const id of ids) grid.appendChild(buildCell(id));
      wrap.append(head, grid);
    };
    // "Recently used" first (Word parity) — only the ids we still know how to build.
    const recent = readRecent(RECENT_KEY, 8).filter((id) => id in items);
    if (recent.length) section(say("ribbon.recentlyUsed"), recent);
    for (const c of categories) section(c.title, c.ids);
    arrowKeys(cellEls, COLS);
    wrap.append(label);
    openPop(anchor, wrap);
    // Move focus into the gallery so the arrows/Enter drive it straight away (the
    // popover keeps editor focus on mouse-open; a keyboard user lands on cell 0).
    setTimeout(() => cellEls[0]?.focus(), 0);
  };

  /** Hyperlink dialog: a web address OR a place in this document (a bookmark, via
   *  an `#anchor` link — this is what gives bookmarks a consumer, critique B7).
   *  `url` pre-fills the field; a leading `#` opens the document-anchor mode with
   *  that bookmark selected. */
  const linkDialog = (anchor: HTMLElement, url = ""): void => {
    const bookmarks = Object.keys(editor.getDocument().bookmarks ?? {}).filter((b) => !isHiddenBookmark(b) || url === `#${b}`).sort((a, b) => a.localeCompare(b));
    const startInternal = url.startsWith("#");
    const wrap = el("div", "cw-dialog");

    // Mode toggle — Web address / This document.
    const tabs = el("div", "row");
    tabs.style.cssText = "gap:4px;margin-bottom:8px;";
    const TAB_BASE = "flex:1 1 auto;padding:5px 8px;border:1px solid #d0d4d9;border-radius:6px;cursor:pointer;font-size:12px;";
    const TAB_ACTIVE = TAB_BASE + "border-color:#1a73e8;color:#1a73e8;background:#eef4fe;";
    const TAB_IDLE = TAB_BASE + "color:#3c4043;background:#fff;";
    const mkTab = (label: string): HTMLButtonElement => {
      const b = el("button");
      b.textContent = label;
      b.style.cssText = TAB_IDLE;
      b.addEventListener("mousedown", (e) => e.preventDefault());
      return b;
    };
    const webTab = mkTab(say("ribbon.webAddress"));
    const docTab = mkTab(say("ribbon.thisDocument"));
    tabs.append(webTab, docTab);

    // Web address field.
    const lab = el("label");
    lab.textContent = say("ribbon.address");
    const input = el("input");
    input.type = "text";
    input.placeholder = "https://example.com";
    input.value = startInternal ? "" : url;
    input.addEventListener("mousedown", (e) => e.stopPropagation()); // allow focus
    lab.appendChild(input);

    // Bookmark picker (in-document anchor).
    const bmLab = el("label");
    bmLab.textContent = say("ribbon.bookmark");
    const bmSel = el("select");
    bmSel.style.cssText = "width:100%;height:28px;border:1px solid #d0d4d9;border-radius:6px;padding:0 6px;";
    for (const b of bookmarks) {
      const o = document.createElement("option");
      o.value = b;
      o.textContent = b;
      bmSel.append(o);
    }
    if (startInternal) bmSel.value = url.slice(1);
    bmSel.disabled = bookmarks.length === 0;
    bmSel.addEventListener("mousedown", (e) => e.stopPropagation());
    bmLab.appendChild(bmSel);
    const bmNote = el("div");
    bmNote.style.cssText = "font-size:11px;color:#9aa0a6;margin-top:4px;";
    bmNote.textContent = say("ribbon.noBookmarksYet");

    let mode: "web" | "doc" = startInternal && bookmarks.length > 0 ? "doc" : "web";
    const applyMode = (): void => {
      const web = mode === "web";
      lab.style.display = web ? "" : "none";
      bmLab.style.display = web ? "none" : "";
      bmNote.style.display = !web && bookmarks.length === 0 ? "" : "none";
      webTab.style.cssText = web ? TAB_ACTIVE : TAB_IDLE;
      docTab.style.cssText = web ? TAB_IDLE : TAB_ACTIVE;
      apply.disabled = !web && bookmarks.length === 0;
    };
    webTab.addEventListener("click", () => { mode = "web"; applyMode(); setTimeout(() => input.focus(), 0); });
    docTab.addEventListener("click", () => { mode = "doc"; applyMode(); });

    const row = el("div", "row");
    const remove = el("button", "danger");
    remove.textContent = say("common.remove");
    remove.addEventListener("click", () => {
      closePop();
      editor.dispatch(setLinkCmd(null));
      editor.focus();
    });
    const apply = el("button", "primary");
    apply.textContent = say("common.apply");
    const doApply = (): void => {
      const target = mode === "doc"
        ? (bmSel.value ? `#${bmSel.value}` : null)
        : (input.value.trim() === "" ? null : linkFromField(input.value.trim()));
      if (mode === "doc" && bookmarks.length === 0) return;
      closePop();
      // Between words there is no text to link, so the address becomes the text.
      editor.dispatch((s) => setLinkCmd(target)(s) ?? (target ? insertLink(mode === "doc" ? bmSel.value : input.value.trim(), target)(s) : null));
      editor.focus();
    };
    apply.addEventListener("click", doApply);
    input.addEventListener("keydown", (e) => {
      if (e.key === "Enter") {
        e.preventDefault(); // the document has the focus by then, and would take it as a new paragraph
        doApply();
      }
      e.stopPropagation();
    });
    row.append(remove, apply);
    wrap.append(tabs, lab, bmLab, bmNote, row);
    applyMode();
    openPop(anchor, wrap);
    setTimeout(() => (mode === "web" ? input : bmSel).focus(), 0);
  };
  // Expose the link dialog to the hyperlink context toolbar (built outside this
  // ribbon closure).
  openLinkDialog = linkDialog;

  /** Open the Font dialog seeded from the caret's effective style; Apply routes
   *  the edited patch through setCharStyle (one undoable edit over the selection,
   *  or the pending typing-style when the caret is collapsed). */
  const openFontDialog = (): void => withFontDialog(({ showFontDialog }) => {
    if (teardown.signal.aborted) return;
    const f = editor.currentFormat();
    showFontDialog({
      surfaces,
      initial: {
        underline: f.underline,
        underlineStyle: f.underlineStyle,
        underlineColor: f.underlineColor,
        caps: f.caps,
        smallCaps: f.smallCaps,
        doubleStrikethrough: f.doubleStrikethrough,
        positionPx: f.positionPx,
        widthScalePct: f.widthScalePct,
        letterSpacingPx: f.letterSpacingPx,
        kerningMinPx: f.kerningMinPx,
        emphasisMark: f.emphasisMark,
        outline: f.outline,
        shadow: f.shadow,
        emboss: f.emboss,
        imprint: f.imprint,
        fitTextPx: f.fitTextPx,
      },
      onApply: (patch) => {
        editor.setCharStyle(patch);
        editor.focus();
      },
    });
  });

  const downloadText = (format: TextFormat): void =>
    void exportText(format).then(
      (blob) => downloadBlob(blob, `${currentDocBaseName()}.${format}`),
      (e) => {
        console.error(`[export-${format}] failed`, e);
        showNotice(say("messages.notExported"), "warning");
      },
    );
  /** Runs the export pipeline. Resolves true when the bytes reached their
   *  destination (host onSave or download), false when it failed — errors are
   *  reported here, not thrown, so callers that re-baseline saved state (the Ctrl+S
   *  indicator) can tell a real save from a swallowed failure. */
  const exportAs = async (format: ExportFormat): Promise<boolean> => {
    // Rendering (especially PDF) can take a few seconds; show the busy overlay so
    // the app doesn't look hung. Dropped before any onSave dialog / download so it
    // doesn't sit behind a native Save sheet.
    const busy = showBusy(say("messages.exporting", { format: format.toUpperCase() }));
    try {
      const { bytes, warnings } = await exportReviewed(format, format === "docx" ? toolbarExport : "reject");
      busy.done();
      if (warnings.length > 0) console.warn(`[export-${format}] warnings`, warnings);
      sayWhatIsMissing(warnings, format);
      const blob = blobFor(format, bytes);
      // With an embedder onSave hook, hand off the file instead of downloading;
      // the host routes it to its own pipeline (upload, persist, custom download).
      if (runtime.onSave) {
        await runtime.onSave({ blob, bytes, format, warnings });
        return true;
      }
      downloadBlob(blob, `${currentDocBaseName()}.${format}`);
      return true;
    } catch (err) {
      console.error(`[export-${format}] failed`, err);
      return false;
    } finally {
      busy.done(); // idempotent — covers the error path
    }
  };
  const stylesheet = (): ReturnType<typeof defaultStylesheet> =>
    editor.getDocument().stylesheet ?? defaultStylesheet();

  // ===== File tab (simplified backstage: open / export / undo) =============
  const fileTab = tab("file", say("ribbon.file"), "file");
  group(fileTab, "ribbon.open");
  bigBtn(ICONS.open, "ribbon.openDocx", "ribbon.openAWordDocument", () => {
    const input = el("input");
    input.type = "file";
    input.accept = `.docx,${DOCX_MIME}`;
    input.addEventListener("change", () => {
      const file = input.files?.[0];
      if (file) void openDocxFile(file, true);
    });
    input.click();
  });

  // Share (online only): publish the current doc and surface a join link. Also
  // used by openDocx auto-publish via showShareDialog below.
  showShareDialog = (link: string): void => {
    const back = el("div");
    back.style.cssText =
      "position:fixed;inset:0;z-index:60;background:rgba(0,0,0,0.25);display:flex;align-items:center;justify-content:center;";
    const wrap = el("div", "cw-dialog");
    wrap.style.cssText = "background:#fff;border:1px solid #c8c6c4;border-radius:8px;box-shadow:0 8px 30px rgba(0,0,0,0.25);";
    const lab = el("label");
    lab.textContent = say("ribbon.shareWithLink");
    const input = el("input");
    input.type = "text";
    input.value = link;
    input.readOnly = true;
    lab.appendChild(input);
    const row = el("div", "row");
    const closeBtn = el("button");
    closeBtn.textContent = say("common.close");
    const close = (): void => {
      surface.release();
      back.remove();
    };
    closeBtn.addEventListener("click", close);
    const copyBtn = el("button", "primary");
    copyBtn.textContent = say("ribbon.copyLink");
    copyBtn.addEventListener("click", () => {
      void navigator.clipboard?.writeText(link);
      copyBtn.textContent = say("ribbon.copied");
      setTimeout(() => (copyBtn.textContent = say("ribbon.copyLink")), 1500);
    });
    back.addEventListener("mousedown", (e) => {
      if (e.target !== back) return;
      e.preventDefault(); // or the press takes the focus from the text again
      close();
    });
    row.append(closeBtn, copyBtn);
    wrap.append(lab, row);
    back.appendChild(wrap);
    markLanguage(back);
    document.body.appendChild(back);
    const surface = surfaces.open({ el: back, close, kind: "dialog" });
    setTimeout(() => input.select(), 0);
  };

  if (online) {
    group(fileTab, "ribbon.share");
    bigBtn(ICONS.share, "ribbon.shareLink", "ribbon.publishGetAShareableLink", () => {
      void goOnlineWithCurrentDoc().catch((e) => showNotice(say("ribbon.shareFailed", { why: e instanceof Error ? e.message : String(e) }), "warning"));
    });
  }

  // Export buttons are independently hideable (view.exportPdf / view.exportDocx)
  // for embedders that route saving through their own pipeline (onSave / the
  // exportDocx()/exportPdf() handle methods). Skip the group entirely if both off.
  const showExportPdf = runtime.view?.exportPdf ?? true;
  const showExportDocx = runtime.view?.exportDocx ?? true;
  const showExportText = runtime.view?.exportText ?? (showExportPdf || showExportDocx);
  if (showExportPdf || showExportDocx || showExportText) {
    group(fileTab, "ribbon.export");
    if (showExportPdf) txtBtn("PDF", "ribbon.exportToPdf", () => withCurrentLists(() => void exportAs("pdf")), "font-size:11px;font-weight:600;");
    if (showExportDocx) txtBtn("DOCX", toolbarExport === "keep" ? "ribbon.exportToDocxWithSuggestionsAnd" : "ribbon.exportToDocx", () => void exportAs("docx"), "font-size:11px;font-weight:600;");
    if (showExportText) {
      const more = txtBtn(
        say("ribbon.moreFormats"),
        "ribbon.exportAsAWebPageMarkdown",
        () =>
          menuUnder(
            more,
            menu([
              { label: say("ribbon.webPage"), onClick: () => downloadText("html") },
              { label: say("ribbon.markdown"), onClick: () => downloadText("md") },
              { label: say("ribbon.plainText"), onClick: () => downloadText("txt") },
            ]),
          ),
        "font-size:11px;font-weight:600;",
        true,
      );
    }
  }
  if (showPrint) {
    group(fileTab, "common.print");
    btn(ICONS.print, "ribbon.printKey", printFromUi);
  }
  if (online) {
    group(fileTab, "ribbon.history");
    btn(ICONS.activity, "ribbon.versionHistory", () => showHistory()).classList.add("cw-history-btn");
  }
  group(fileTab, "common.undo");
  btn(ICONS.undo, "ribbon.undoKey", () => editor.undo());
  btn(ICONS.redo, "ribbon.redoKey", () => editor.redo());

  // ---- Settings surface (File ▸ Settings + the "Settings" palette entry, FIX 2) --
  // The home for application PREFERENCES — things that are NOT document-authoring
  // commands and so were homeless (theme had no in-UI control at all; the chrome
  // preset was embedder-only). Word's "File ▸ Options" convention, minus a top-level
  // ribbon tab. One dialog structured as groups, so future prefs slot in without a
  // redesign. The File-tab button below is harvested into the command palette, which
  // is how it stays reachable under the minimal chrome (which has no File tab).
  const openSettings = (): void => {
    const groups: SettingsGroup[] = [];
    const appearance: SettingsGroup["rows"] = [];
    if (themeUiOffered) { // hidden until the dark theme is polished (THEME_UI_READY)
      appearance.push({
        id: "appearance.theme",
        label: say("settings.theme"),
        hint: say("settings.themeHint"),
        options: [
          { value: "light", label: say("settings.light") },
          { value: "dark", label: say("settings.dark") },
          { value: "system", label: say("settings.matchSystem") },
        ],
        get: () => getThemePref(),
        set: (v) => setThemePref(v as ThemePref),
      });
    }
    if (config.settings.chrome) {
      appearance.push({
        id: "appearance.chrome",
        label: say("settings.toolbar"),
        hint: say("settings.toolbarHint"),
        options: [
          { value: "ribbon", label: say("settings.ribbon") },
          { value: "minimal", label: say("settings.minimal") },
        ],
        get: () => getChromePref(),
        set: (v) => setChromePref(v as ChromePreset),
      });
    }
    appearance.push({
      id: "appearance.units",
      label: say("settings.lengthsIn"),
      hint: say("settings.unitsHint"),
      options: [
        { value: "cm", label: say("settings.centimetres") },
        { value: "in", label: say("settings.inches") },
      ],
      get: () => lengthUnit(),
      set: (v) => { setLengthUnit(v as LengthUnit); refreshRuler(); },
    });
    groups.push({ title: say("settings.appearance"), rows: appearance });
    if (!readonly) {
      const row = (rule: AutoformatRule, label: string, hint: string): SettingsGroup["rows"][number] => ({
        id: `autoformat.${rule}`,
        label,
        hint,
        beside: true,
        options: [
          { value: "on", label: say("settings.on") },
          { value: "off", label: say("settings.off") },
        ],
        get: () => (isAutoformatOn(rule) ? "on" : "off"),
        set: (v) => writePref(autoformatPref(rule), v),
      });
      groups.push({
        title: say("settings.whileYouType"),
        rows: [
          row("quotes", say("settings.curlyQuotes"), say("settings.quotesHint")),
          row("dashes", say("settings.dashes"), say("settings.dashesHint")),
          row("symbols", say("ribbon.symbols"), say("settings.symbolsHint")),
          row("fractions", say("settings.fractions"), say("settings.fractionsHint")),
          row("ordinals", say("settings.ordinals"), say("settings.ordinalsHint")),
          row("links", say("settings.links"), say("settings.linksHint")),
          row("lists", say("settings.lists"), say("settings.listsHint")),
          row("headings", say("settings.headings"), say("settings.headingsHint")),
          row("lines", say("ribbon.lines"), say("settings.linesHint")),
        ],
      });
    }
    withSettingsDialog(({ showSettingsDialog }) => {
      if (!teardown.signal.aborted) showSettingsDialog({ surfaces, groups });
    });
  };
  // Every row is individually gated, so "enabled" alone can still leave nothing to
  // show — with the Theme row held back by THEME_UI_READY, `settings.chrome: false`
  // empties the dialog. Don't offer a button that opens a blank surface.
  if (config.settings.enabled && (themeUiOffered || config.settings.chrome || !readonly)) {
    group(fileTab, "ribbon.settings");
    // Title is plain "Settings" so the command palette (which harvests the ribbon by
    // button title) lists it as exactly "Settings" — the required reach under the
    // minimal chrome, which has no File tab.
    bigBtn(ICONS.settings, "ribbon.settings", "ribbon.settings", () => openSettings());
  }

  // ===== Home tab ==========================================================
  const home = tab("home", say("ribbon.tabHome"));

  // ---- Clipboard ----
  group(home, "ribbon.clipboard");
  bigBtn(ICONS.paste, "ribbon.paste", "ribbon.pasteKey", () => editor.paste(), true);
  {
    const stack = el("div");
    stack.style.cssText = "display:flex;flex-direction:column;gap:1px;";
    const prev = controls;
    controls = stack;
    btn(ICONS.cut, "ribbon.cutKey", () => editor.cut());
    btn(ICONS.copy, "ribbon.copyKey", () => editor.copy());
    btn(ICONS.painter, "ribbon.formatPainter", () => editor.armFormatPainter(false));
    controls = prev;
    controls.appendChild(stack);
  }

  // ---- Font ----
  const fontRow = groupRows(home, "ribbon.font");
  fontRow();
  const fontSelect = select("ribbon.fontFamily", 150);
  // Labels show the bundled clone we actually render — e.g. "Calibri (Carlito)".
  // Per-instance: built-ins minus disableBuiltin, plus this mount's custom fonts.
  for (const f of toolbarFonts(config.fonts)) opt(fontSelect, f.value, f.label);
  fontSelect.addEventListener("change", () => {
    editor.setCharStyle({ fontFamily: fontSelect.value });
    editor.focus();
  });
  // The model is px-native; Word shows POINTS. Convert on read/write (96dpi:
  // 1pt = 4/3 px). The displayed value snaps to the nearest half-point.
  const pxToPt = (px: number): number => Math.round(sharedPxToPt(px) * 2) / 2;
  const ptToPx = (pt: number): number => sharedPtToPx(pt);
  const sizeInput = el("input");
  sizeInput.type = "number";
  sizeInput.lang = "en"; // dot decimal for 10.5pt regardless of OS locale (V4)
  sizeInput.min = "1";
  sizeInput.max = "72";
  sizeInput.step = "0.5";
  sizeInput.title = say("ribbon.fontSize");
  sizeInput.style.cssText = "width:46px;padding:0 4px;";
  sizeInput.addEventListener("mousedown", (e) => e.stopPropagation());
  /** Apply a size given in POINTS (clamped to the model's 6–96px range). */
  const setSizePt = (pt: number): void => {
    if (!Number.isFinite(pt)) return;
    const px = Math.min(96, Math.max(6, ptToPx(pt)));
    editor.setCharStyle({ fontSizePx: px });
    editor.focus();
  };
  sizeInput.addEventListener("change", () => setSizePt(Number(sizeInput.value)));
  // Editable combo: type any size in the field, or click the caret for a Word
  // preset. (A `<datalist>` dropdown never opens for `type=number` in Chromium,
  // so we render our own menu — which also keeps the typed field + spinner.)
  const SIZE_PRESETS = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 48, 72];
  const sizeWrap = el("div");
  sizeWrap.style.cssText = "display:inline-flex;align-items:stretch;";
  const sizeCaret = el("button", "rib-btn");
  sizeCaret.title = say("ribbon.fontSizePresets");
  sizeCaret.setAttribute("aria-label", say("ribbon.fontSizePresets"));
  sizeCaret.innerHTML = CARET;
  sizeCaret.style.cssText = "padding:0 1px;min-width:14px;";
  sizeCaret.addEventListener("mousedown", (e) => e.preventDefault());
  sizeCaret.addEventListener("click", () => {
    const entries: MenuEntry[] = SIZE_PRESETS.map((p) => ({
      kind: "item",
      label: String(p),
      onClick: () => {
        sizeInput.value = String(p);
        setSizePt(p);
      },
    }));
    menuUnder(sizeWrap, entries);
  });
  sizeWrap.append(sizeInput, sizeCaret);
  controls.appendChild(sizeWrap);
  ribRegister(sizeWrap, "font-size");
  txtBtn("A", "ribbon.growFont", () => editor.stepFontSize(1, "preset"), "font-size:15px;font-weight:600;");
  txtBtn("A", "ribbon.shrinkFont", () => editor.stepFontSize(-1, "preset"), "font-size:10px;font-weight:600;");
  const CASES: { label: string; mode: CaseMode }[] = [
    { label: say("ribbon.sentenceCase"), mode: "sentence" },
    { label: say("ribbon.caseLower"), mode: "lower" },
    { label: say("ribbon.caseUpper"), mode: "upper" },
    { label: say("ribbon.capitalizeEachWord"), mode: "title" },
    { label: say("ribbon.caseToggle"), mode: "toggle" },
  ];
  const caseBtn = txtBtn("Aa", "ribbon.changeCase", () => {}, "font-weight:600;", true);
  caseBtn.addEventListener("click", () =>
    menuUnder(
      caseBtn,
      menu(
        CASES.map((c) => ({
          label: c.label,
          onClick: () => {
            editor.dispatch(changeCaseCmd(c.mode));
            editor.focus();
          },
        })),
      ),
    ),
  );
  btn(ICONS.clearFormat, "ribbon.clearAllFormatting", () => {
    editor.dispatch(clearCharFormatting());
    editor.dispatch(applyNamedStyle("Normal"));
    editor.focus();
  });

  fontRow();
  toggle(txtBtn("B", "ribbon.boldKey", () => editor.toggleStyle("bold"), "font-weight:700;"), (f) => f.bold);
  toggle(txtBtn("I", "ribbon.italicKey", () => editor.toggleStyle("italic"), "font-style:italic;font-family:Georgia,serif;"), (f) => f.italic);
  toggle(txtBtn("U", "ribbon.underlineKey", () => editor.toggleStyle("underline"), "text-decoration:underline;"), (f) => f.underline);
  toggle(txtBtn("ab", "ribbon.strikethroughKey", () => editor.toggleStyle("strikethrough"), "text-decoration:line-through;"), (f) => f.strikethrough);
  toggle(txtBtn("x²", "ribbon.superscriptKey", () => editor.dispatch(toggleVerticalAlign("super"))), (f) => f.superscript);
  toggle(txtBtn("x₂", "ribbon.subscriptKey", () => editor.dispatch(toggleVerticalAlign("sub"))), (f) => f.subscript);
  toggle(txtBtn("AB", "ribbon.allCaps", () => editor.toggleStyle("caps"), "font-size:11px;font-weight:600;letter-spacing:.5px;"), (f) => f.caps);
  toggle(txtBtn("Ab", "ribbon.smallCaps", () => editor.toggleStyle("smallCaps"), "font-variant:small-caps;font-size:12px;font-weight:600;"), (f) => f.smallCaps);
  toggle(txtBtn("ab", "ribbon.doubleStrikethrough", () => editor.toggleStyle("doubleStrikethrough"), "text-decoration:line-through double;"), (f) => f.doubleStrikethrough);
  sep();
  // Home-tab dialog-launcher for the full Font dialog (caps, underline style +
  // colour, raise/lower, scaling, spacing, kerning, emphasis, text effects).
  btn(`<span style="color:#2b579a;font-weight:700;">A</span>`, "ribbon.fontDialog", () => openFontDialog());
  // Highlight: face toggles the last colour (re-click clears); caret opens the
  // palette, where "No Color" strips the highlight.
  swatch({
    face: ICONS.highlight,
    initial: "#ffeb3b",
    label: "ribbon.textHighlightColour",
    apply: (c) => editor.dispatch(toggleHighlight(c)),
    clearLabel: say("ribbon.noColor"),
    onClear: () => editor.setCharStyle({ highlightColor: undefined }),
    active: (f) => f.highlight,
  });
  // Font colour: face applies the last colour; palette "Automatic" resets it.
  swatch({
    face: `<span style="font-weight:700;">A</span>`,
    initial: "#e00000",
    label: "ribbon.fontColour",
    apply: (c) => editor.setCharStyle({ color: c }),
    clearLabel: say("ribbon.automatic"),
    onClear: () => editor.setCharStyle({ color: "#202124" }),
  });
  // Hyperlink lives on Insert ▸ Links (the canonical spot, like Word) — not
  // duplicated here in the Font group.

  // ---- Paragraph ----
  const paraRow = groupRows(home, "ribbon.paragraph");
  paraRow();
  listSplit(ICONS.bullets, "ribbon.bulletedList", () => toggleList("bullet"), (f) => f.listKind === "bullet", [
    { label: say("ribbon.bulletDisc"), cmd: () => applyListStyleCmd(defaultListDefinition("bullet")) },
    { label: say("ribbon.bulletCircle"), cmd: () => applyListStyleCmd(bulletListDefinition("bullets-circle", "◦")) },
    { label: say("ribbon.bulletSquare"), cmd: () => applyListStyleCmd(bulletListDefinition("bullets-square", "▪")) },
    { label: say("ribbon.bulletDash"), cmd: () => applyListStyleCmd(bulletListDefinition("bullets-dash", "–")) },
    { label: say("ribbon.bulletArrow"), cmd: () => applyListStyleCmd(bulletListDefinition("bullets-arrow", "➤")) },
  ]);
  listSplit(ICONS.numbering, "ribbon.numberedListKey", () => toggleList("decimal"), (f) => f.listKind === "number", [
    { label: say("ribbon.numbersDecimal"), cmd: () => applyListStyleCmd(defaultListDefinition("decimal")) },
    { label: say("ribbon.numbersParenthesis"), cmd: () => applyListStyleCmd(numberListDefinition("numbers-paren", "decimal", ")")) },
    { label: say("ribbon.numbersLowerLetter"), cmd: () => applyListStyleCmd(numberListDefinition("numbers-lalpha", "lowerLetter", ".")) },
    { label: say("ribbon.numbersUpperLetter"), cmd: () => applyListStyleCmd(numberListDefinition("numbers-ualpha", "upperLetter", ".")) },
    { label: say("ribbon.numbersLowerRoman"), cmd: () => applyListStyleCmd(numberListDefinition("numbers-lroman", "lowerRoman", ".")) },
    { label: say("ribbon.numbersUpperRoman"), cmd: () => applyListStyleCmd(numberListDefinition("numbers-uroman", "upperRoman", ".")) },
  ]);
  btn(ICONS.multilevel, "ribbon.multilevelList", () => editor.dispatch(toggleMultilevelList()));
  sep();
  btn(ICONS.indentDecrease, "ribbon.decreaseIndent", () => editor.dispatch(adjustIndentCmd(-config.behavior.indentStepPx)));
  btn(ICONS.indentIncrease, "ribbon.increaseIndent", () => editor.dispatch(adjustIndentCmd(config.behavior.indentStepPx)));
  marksToggleBtn();

  paraRow();
  toggle(btn(ICONS.alignLeft, "ribbon.alignLeftKey", () => editor.align("left")), (f) => f.align === "left");
  toggle(btn(ICONS.alignCenter, "ribbon.centerKey", () => editor.align("center")), (f) => f.align === "center");
  toggle(btn(ICONS.alignRight, "ribbon.alignRightKey", () => editor.align("right")), (f) => f.align === "right");
  toggle(btn(ICONS.alignJustify, "ribbon.justifyKey", () => editor.align("justify")), (f) => f.align === "justify");
  sep();
  // Paragraph writing direction (OOXML w:bidi). RTL right-aligns + reorders.
  toggle(txtBtn("LTR", "ribbon.leftToRightParagraph", () => editor.dispatch(setDirection("ltr"))), (f) => f.direction !== "rtl");
  toggle(txtBtn("RTL", "ribbon.rightToLeftParagraph", () => editor.dispatch(setDirection("rtl"))), (f) => f.direction === "rtl");
  sep();
  const spacing = new Intl.NumberFormat(textLocale(), { minimumFractionDigits: 1 });
  const SPACINGS = [1, 1.15, 1.5, 2, 2.5, 3].map((v) => ({ v, l: spacing.format(v) })); // "1.0", "1.15"
  let curLineHeight: number | null = null;
  // Opens the full Paragraph dialog (borders, shading, line-spacing rule, widow
  // control, vertical alignment, …) seeded from the caret paragraph's style. One OK
  // = one undo step (the dialog commits a single setParaProps patch).
  let paraDlg: ParagraphDialogHandle | null = null;
  teardown.signal.addEventListener("abort", () => paraDlg?.close(), { once: true });
  const openParagraphDialog = (): void => withParagraphDialog(({ showParagraphDialog }) => {
    if (teardown.signal.aborted) return;
    const ps = editor.currentParaStyle();
    if (!ps) return;
    paraDlg?.close();
    paraDlg = showParagraphDialog(
      {
        borders: ps.borders,
        shading: ps.shading ?? null,
        contextualSpacing: ps.contextualSpacing ?? false,
        lineRule: ps.lineRule ?? "auto",
        lineHeight: ps.lineHeight ?? 1,
        lineHeightPx: ps.lineHeightPx ?? 16,
        widowControl: ps.widowControl ?? true, // Word default is ON
        textAlignment: ps.textAlignment ?? "baseline",
        mirrorIndents: ps.mirrorIndents ?? false,
        suppressLineNumbers: ps.suppressLineNumbers ?? false,
        adjustRightInd: ps.adjustRightInd ?? false,
      },
      {
        surfaces,
        apply: (patch) => {
          editor.dispatch(setParaProps(patch));
          editor.focus();
        },
      },
    );
    // Let replaceDocument() tear this dialog down if the editor is rebuilt while it's open.
    closeParaDialog = () => { paraDlg?.close(); paraDlg = null; closeParaDialog = () => {}; };
  });
  const spacingBtn = btn(ICONS.lineSpacing, "ribbon.lineSpacing", () => {}, true);
  spacingBtn.addEventListener("click", () =>
    menuUnder(
      spacingBtn,
      menu([
        ...SPACINGS.map((s) => ({
          label: s.l,
          current: curLineHeight !== null && Math.abs(curLineHeight - s.v) < 1e-6,
          onClick: () => {
            // Picking a multiplier clears any fixed rule (lineRule/lineHeightPx aren't
            // `| undefined` under exactOptionalPropertyTypes; Object.assign sets the
            // explicit-undefined keys setParaStyle uses to remove them).
            const patch: Partial<ParaStyle> = { lineHeight: s.v };
            Object.assign(patch, { lineRule: undefined, lineHeightPx: undefined });
            editor.dispatch(setParaProps(patch));
            editor.focus();
          },
        })),
        { label: say("ribbon.lineSpacingOptions"), onClick: openParagraphDialog },
      ]),
    ),
  );
  // One entry point to the Paragraph dialog, which covers both borders and
  // shading (was two separate buttons opening the identical dialog).
  btn(ICONS.borders, "ribbon.bordersShading", openParagraphDialog, true);

  // ---- Styles (visual gallery) ----
  group(home, "ribbon.styles");
  const styleGallery = el("div", "rib-gallery");
  const styleCards = new Map<string, HTMLButtonElement>();
  // One child document renders every card's swatch — a real, document-styled
  // sample (correct font/weight/size/color) instead of damped CSS. Recreated on
  // rebuild so removed cards' surfaces are torn down.
  let galleryChild: ReturnType<typeof editor.createChild> | null = null;
  let galleryEditor: typeof editor | null = null; // the one it draws with
  let styleMgr: StyleManagerHandle | null = null;
  let devPanel: DevPanelHandle | null = null;
  let pageLayoutDlg: PageLayoutHandle | null = null;
  let sizePosDlg: ShapeSizePositionHandle | null = null;
  let organizeDlg: OrganizePagesHandle | null = null;
  const openOrganize = (): void => {
    if (organizeDlg) { organizeDlg.close(); organizeDlg = null; return; }
    withOrganizePages(({ showOrganizePages }) => {
      if (!teardown.signal.aborted) organizeDlg = showOrganizePages({ surfaces, editor, fontRegistry, theme: config.theme, onClose: () => { organizeDlg = null; } });
    });
  };
  let symbolPicker: SymbolPickerHandle | null = null;

  // Size & Position dialog (B2), shared by the ribbon Shape group and the shape
  // right-click menu (via the onEditShapeSizePosition option hook). Toggles: a
  // second trigger while it's open closes it.
  openShapeSizePosition = (): void => {
    if (sizePosDlg) { sizePosDlg.close(); sizePosDlg = null; return; }
    if (!editor.getSelectedShape()) return;
    withShapeSizePosition(({ showShapeSizePosition }) => {
      if (teardown.signal.aborted || sizePosDlg || !editor.getSelectedShape()) return;
      sizePosDlg = showShapeSizePosition({ surfaces, editor, onClose: () => { sizePosDlg = null; } });
    });
  };
  // "Show only styles in use" filter. Since import now keeps every defined style
  // (so authored styles round-trip), a heavy imported doc can crowd the gallery —
  // this collapses it to styles actually applied in the document.
  let hideUnusedStyles = false;
  /** Style ids applied anywhere in the document (paragraph namedStyle + run charStyleId). */
  const usedStyleIds = (): Set<string> => {
    const used = new Set<string>();
    for (const p of paragraphsOf(editor.getDocument())) {
      if (p.style.namedStyle) used.add(p.style.namedStyle);
      for (const r of p.runs) if (r.style.charStyleId) used.add(r.style.charStyleId);
    }
    return used;
  };
  const addStyleCard = (id: string, name: string): HTMLButtonElement => {
    const c = el("button", "style-card");
    const isChar = (() => { const st = styleById(stylesheet(), id); return !!st && styleType(st) === "character"; })();
    c.title = isChar ? say("ribbon.characterStyle", { name }) : name;
    c.innerHTML = `<span class="preview"></span><span class="name"></span>`;
    (c.querySelector(".name") as HTMLElement).textContent = isChar ? `${name} ⓐ` : name; // ⓐ marks a character style
    const prev = c.querySelector(".preview") as HTMLElement;
    galleryChild?.render(prev, { kind: "styleSample", styleId: id, sampleText: "AaBbCc" }, { fit: true, widthPx: 70, maxHeightPx: 24 });
    c.addEventListener("mousedown", (e) => e.preventDefault());
    c.addEventListener("click", () => {
      const st = styleById(stylesheet(), id);
      editor.dispatch(st && styleType(st) === "character" ? applyCharStyle(id) : applyNamedStyle(id));
      editor.focus();
    });
    styleCards.set(id, c);
    styleGallery.appendChild(c);
    return c;
  };
  const rebuildStyleGallery = (): void => {
    galleryChild?.destroy();
    galleryChild = (galleryEditor = editor).createChild();
    styleGallery.textContent = "";
    styleCards.clear();
    const sheet = stylesheet();
    // When filtering, always keep the default style and the caret's current style
    // visible so the gallery never hides what's active.
    const used = hideUnusedStyles ? usedStyleIds() : null;
    const curId = editor.currentFormat().styleId;
    const keep = (id: string): boolean => !used || used.has(id) || id === sheet.defaultStyleId || id === curId;
    for (const s of sheet.styles) if (keep(s.id)) addStyleCard(s.id, styleTitle(s.name));
  };
  rebuildStyleGallery();
  controls.appendChild(styleGallery);
  ribRegister(styleGallery, "gallery");
  btn(ICONS.stylePencil, "ribbon.updateCurrentStyleToMatchSelection", () => {
    const id = editor.currentFormat().styleId;
    if (id) editor.dispatch(updateStyleToSelection(id));
  });
  const openStyleManager = (sel?: { kind: "paragraph" | "character"; id: string }): void => {
    if (styleMgr) { styleMgr.refresh(); return; }
    withStyleManager(({ showStyleManager }) => {
      if (teardown.signal.aborted) return;
      styleMgr = showStyleManager({
        surfaces,
        editor,
        ...(sel ? { initialSelection: sel } : {}),
        onClose: () => { styleMgr = null; },
      });
    });
  };
  btn(ICONS.styleNew, "ribbon.manageStyles", () => {
    const id = editor.currentFormat().styleId;
    openStyleManager(id ? { kind: "paragraph", id } : undefined);
  });
  const filterBtn = btn(ICONS.filter, "ribbon.showOnlyStylesInUse", () => {
    hideUnusedStyles = !hideUnusedStyles;
    filterBtn.classList.toggle("active", hideUnusedStyles);
    filterBtn.title = hideUnusedStyles ? say("ribbon.showAllStyles") : say("ribbon.showOnlyStylesInUse");
    rebuildStyleGallery();
  });

  // ---- Editing ----
  group(home, "ribbon.groupEditing");
  {
    const col = el("div");
    col.style.cssText = "display:flex;flex-direction:column;gap:1px;";
    const prev = controls;
    controls = col;
    const wide = "width:100%;justify-content:flex-start;gap:4px;";
    const ed = (icon: string, caption: Label, label: Label, onClick: () => void): void => {
      const b = btn(icon + "<span></span>", label, onClick);
      b.lastElementChild!.textContent = say(caption);
      b.style.cssText = wide;
    };
    ed(ICONS.find, "ribbon.find", "ribbon.findKey", () => openFind());
    ed(ICONS.replace, "common.replace", "ribbon.replaceKey", () => openFind());
    ed(ICONS.select, "ribbon.selectAll", "ribbon.selectAllKey", () => editor.selectAll());
    controls = prev;
    controls.appendChild(col);
  }

  // ===== Insert tab ========================================================
  const insert = tab("insert", say("ribbon.tabInsert"));
  // With an object selected there is no caret, and what is inserted goes behind the object.
  const behindObject = (): void => {
    const id = editor.getSelectedObject();
    if (id) editor.dispatch(caretBehindObject(id));
  };
  // Before the button's own listener. A `block` is a table, break, drawing or list, which a
  // table cell doesn't take.
  const inserts = (button: HTMLButtonElement, block = false): HTMLButtonElement => {
    button.addEventListener("click", (e) => {
      const id = editor.getSelectedObject();
      if (!id || !block || containerOf(editor.getDocument(), id)) return behindObject();
      e.stopImmediatePropagation();
      showNotice(say("ribbon.notInACell"), "info");
    }, { capture: true });
    return button;
  };
  const insertDate = (format: string, locale: string, update: boolean): void => {
    if (update) editor.dispatch(insertFieldCmd({ type: "DATE", format }, undefined, locale));
    // Plain text of that language too, or the month is marked as misspelled.
    else editor.dispatch((state) => insertText(dateExample(format, locale))({ ...state, pendingStyle: { ...state.pendingStyle, lang: { val: locale } } }));
    editor.focus();
  };
  const openDateDialog = (): void => {
    void import("./ui/dateDialog").then(({ showDateDialog }) => {
      if (!teardown.signal.aborted) showDateDialog({ surfaces, onApply: insertDate, onClose: () => editor.focus() });
    });
  };
  // As in Word: today, in figures, as a date that updates.
  window.addEventListener(
    "keydown",
    (e) => {
      if (e.defaultPrevented || !e.altKey || !e.shiftKey || e.ctrlKey || e.metaKey || !keyMatches("d", e) || !surfaces.ownsEvent(e) || !canType()) return;
      e.preventDefault();
      const locale = ownLocale();
      behindObject();
      insertDate(dateForms(locale)[1]!, locale, true);
    },
    { signal: teardown.signal },
  );
  group(insert, "ribbon.groupPages");
  inserts(btn(ICONS.pageBreak, "ribbon.pageBreakKey", () => {
    editor.dispatch(insertPageBreak());
    editor.focus();
  }), true);
  const breakBtn = inserts(btn(ICONS.sectionBreak, "ribbon.sectionBreak", () => menuUnder(breakBtn, sectionBreakMenu(editor)), true), true);
  group(insert, "ribbon.headerFooter");
  btn(ICONS.header, "ribbon.header", () => editor.openHeaderFooter("header"));
  btn(ICONS.footer, "ribbon.footer", () => editor.openHeaderFooter("footer"));
  const pageNumberBtn = btn(ICONS.pageNumber, "ribbon.pageNumber", () => menuUnder(pageNumberBtn, pageNumberMenu(editor)), true);
  group(insert, "ribbon.text");
  const dateBtn = inserts(bigBtn(ICONS.sdtDate, "ribbon.date", "ribbon.dateKey", () => openDateDialog()));
  enable(dateBtn, () => editor.getMode() !== "view", say("ribbon.cantChangeNow"));
  group(insert, "ribbon.tables");
  const insTableBtn = btn(ICONS.table, "ribbon.insertTable", () => {}, true);
  inserts(insTableBtn, true).addEventListener("click", () => tableGridPopover(insTableBtn));
  group(insert, "ribbon.illustrations");
  // Pick an image from the device, register its bytes in the shared media store
  // (content-addressed, so it persists + exports), then insert it at the caret at
  // its natural size (capped to a sensible width). Both dispatches run — only the
  // one matching the caret context (body vs table cell) applies.
  const pickAndInsertImage = (): void => {
    const input = el("input");
    input.type = "file";
    input.accept = "image/*";
    input.addEventListener("change", () => {
      const file = input.files?.[0];
      if (!file) return;
      void (async () => {
        const bytes = new Uint8Array(await file.arrayBuffer());
        if (isHuge(bytes)) return showNotice(say("ribbon.tooManyPixels", { name: file.name }), "warning");
        const mime = file.type || "image/png";
        const mediaId = await registerMediaBytes(bytes, mime);
        const src = mediaUrl(mediaId);
        if (!src) return;
        let w = 320;
        let h = 200;
        try {
          const bmp = await createImageBitmap(new Blob([bytes], { type: mime }));
          w = bmp.width;
          h = bmp.height;
          bmp.close();
        } catch {
          /* keep fallback dimensions */
        }
        const MAX_W = 480; // don't overflow the page on a large photo
        if (w > MAX_W) {
          h = Math.round((h * MAX_W) / w);
          w = MAX_W;
        }
        const selected = editor.getSelectedObject();
        if (selected && editor.getSelectedObjectProps()?.kind === "image") {
          editor.dispatch(replaceImage(selected, src, w, h, mediaId));
          editor.focus();
          return;
        }
        behindObject();
        editor.dispatch(insertImage(src, w, h, mediaId)); // top-level caret
        editor.dispatch(insertImageInCell(src, w, h, mediaId)); // table-cell caret
        editor.focus();
      })();
    });
    input.click();
  };
  btn(ICONS.image, "ribbon.insertImageFromYourDevice", () => pickAndInsertImage());
  const insShapeBtn = btn(ICONS.shapes, "ribbon.insertAShape", () => {}, true);
  inserts(insShapeBtn, true).addEventListener("click", () => shapesPopover(insShapeBtn));
  // Picture Tools + Shape Tools are contextual tabs — they appear only when an
  // image / shape is selected, replacing the always-disabled image & shape
  // buttons that used to sit greyed on the Insert tab (critique C5). "Insert a
  // shape" stays on Insert (above); acting on a shape moves to Shape Tools.
  const pictureTab = tab("picture", say("ribbon.pictureTools"), undefined, (f) => f.imageSelected);
  const shapeTab = tab("shape", say("ribbon.shapeTools"), undefined, (f) => f.shapeSelected || f.multipleShapesSelected || f.groupSelected);
  group(pictureTab, "ribbon.groupPicture"); // acts on the selected image
  enable(
    btn(ICONS.wrapSquare, "ribbon.wrapAroundImage", () => {
      const id = editor.getSelectedObject();
      if (id) editor.dispatch(setImageProps(id, { wrap: "square", align: "left" }));
    }),
    (f) => f.imageSelected,
    say("ribbon.selectAnImageFirst"),
  );
  enable(
    btn(ICONS.wrapInline, "ribbon.imageInLine", () => {
      const id = editor.getSelectedObject();
      if (id) editor.dispatch(setImageProps(id, { wrap: "block", align: "center" }));
    }),
    (f) => f.imageSelected,
    say("ribbon.selectAnImageFirst"),
  );
  group(shapeTab, "ribbon.groupShape"); // acts on the selected shape
  const shapeFillBtn = btn(ICONS.shapeFill, "ribbon.shapeFill", () => shapeFillPopover(shapeFillBtn), true);
  enable(shapeFillBtn, (f) => f.shapeSelected, say("ribbon.selectAShapeFirst"));
  const shapeOutlineBtn = btn(ICONS.outline, "ribbon.shapeOutline", () => shapeOutlinePopover(shapeOutlineBtn), true);
  enable(shapeOutlineBtn, (f) => f.shapeSelected, say("ribbon.selectAShapeFirst"));
  // Add / edit the shape's text box body — on the ribbon too, not just the floating
  // toolbar and right-click menu (issue #244 C3). No-ops for a cell-nested shape.
  enable(
    btn(ICONS.shapeTextBox, "ribbon.addOrEditTextInShape", () => {
      editor.addTextToSelectedShape();
    }),
    (f) => f.shapeSelected,
    say("ribbon.selectAShapeFirst"),
  );
  enable(
    btn(ICONS.wrapSquare, "ribbon.wrapAroundShape", () => {
      const id = editor.getSelectedObject();
      if (id) { editor.dispatch(setShapeProps(id, { wrap: "square", align: "left", anchor: null })); editor.focus(); }
    }),
    (f) => f.shapeSelected,
    say("ribbon.selectAShapeFirst"),
  );
  enable(
    btn(ICONS.wrapInline, "ribbon.shapeInLine", () => {
      const id = editor.getSelectedObject();
      if (id) { editor.dispatch(setShapeProps(id, { wrap: "block", align: "center", anchor: null })); editor.focus(); }
    }),
    (f) => f.shapeSelected,
    say("ribbon.selectAShapeFirst"),
  );
  // Layer-vs-text (behind / in front of the body text) — distinct from the z-order
  // buttons below; exposed on the ribbon so it's reachable from every surface, and
  // labelled to disambiguate the two "depth" concepts (issue #244 C2).
  enable(
    btn(ICONS.behindText, "ribbon.moveShapeBehindText", () => {
      const id = editor.getSelectedObject();
      if (id) { editor.dispatch(setShapeLayer(id, true)); editor.focus(); }
    }),
    (f) => f.shapeSelected,
    say("ribbon.selectAShapeFirst"),
  );
  enable(
    btn(ICONS.inFrontText, "ribbon.moveShapeInFrontOfText", () => {
      const id = editor.getSelectedObject();
      if (id) { editor.dispatch(setShapeLayer(id, false)); editor.focus(); }
    }),
    (f) => f.shapeSelected,
    say("ribbon.selectAShapeFirst"),
  );
  enable(
    btn(ICONS.bringFront, "ribbon.shapeToFront", () => {
      const id = editor.getSelectedObject();
      if (id) { editor.dispatch(bringShapeToFront(id)); editor.focus(); }
    }),
    (f) => f.shapeSelected,
    say("ribbon.selectAShapeFirst"),
  );
  enable(
    btn(ICONS.sendBack, "ribbon.shapeToBack", () => {
      const id = editor.getSelectedObject();
      if (id) { editor.dispatch(sendShapeToBack(id)); editor.focus(); }
    }),
    (f) => f.shapeSelected,
    say("ribbon.selectAShapeFirst"),
  );
  enable(
    btn(ICONS.ruler, "ribbon.sizeAndPosition", () => openShapeSizePosition()),
    (f) => f.shapeSelected,
    say("ribbon.selectAShapeFirst"),
  );
  enable(
    btn(ICONS.trash, "ribbon.deleteShape", () => {
      if (editor.getSelectedObject()) {
        editor.deleteSelectedObject();
        editor.focus();
      }
    }),
    (f) => f.shapeSelected,
    say("ribbon.selectAShapeFirst"),
  );
  // F5 group authoring (issue #244) — Group ≥2 selected shapes / Ungroup a group.
  enable(
    btn(ICONS.group, "ribbon.groupShapes", () => { editor.groupShapes(); editor.focus(); }),
    (f) => f.multipleShapesSelected,
    say("ribbon.selectTwoShapes"),
  );
  enable(
    btn(ICONS.ungroup, "ribbon.ungroupShape", () => { editor.ungroupShape(); editor.focus(); }),
    (f) => f.groupSelected,
    say("ribbon.selectAGroupFirst"),
  );
  group(insert, "ribbon.equation");
  let equationEditorLoading = false; // debounce double-clicks while the chunk loads
  inserts(txtBtn("√x", "ribbon.insertEquation", () => {
    if (equationEditorLoading) return;
    equationEditorLoading = true;
    import("./ui/equationEditor")
      .then(({ showEquationEditor }) => {
        if (teardown.signal.aborted) return;
        showEquationEditor({
          surfaces,
          onApply: (eq) => {
            editor.dispatch(eq.display ? insertEquation(eq) : insertInlineEquation(eq));
            editor.focus();
          },
        });
      })
      .catch((e: unknown) => console.warn("[wordcanvas] failed to load the equation editor:", e))
      .finally(() => { equationEditorLoading = false; });
  }, "font-family:Georgia,serif;font-style:italic;"));

  group(insert, "ribbon.symbols");
  // Single floating picker (toggle on re-click); closed on teardown so its
  // backdrop + document-level Escape listener never leak. Mirrors pageLayoutDlg.
  let symbolPickerLoading = false; // debounce double-clicks while the chunk loads
  inserts(btn(ICONS.symbol, "ribbon.insertSymbolOrSpecialCharacter", () => {
    if (symbolPicker) { symbolPicker.close(); return; }
    if (symbolPickerLoading) return;
    symbolPickerLoading = true;
    import("./ui/symbolPicker")
      .then(({ showSymbolPicker }) => {
        if (teardown.signal.aborted || symbolPicker) return;
        symbolPicker = showSymbolPicker({
          surfaces,
          onPick: (font, char) => {
            editor.dispatch(insertSymbolCmd(font, char));
            editor.focus();
          },
          onClose: () => { symbolPicker = null; },
        });
      })
      .catch((e: unknown) => console.warn("[wordcanvas] failed to load the symbol picker:", e))
      .finally(() => { symbolPickerLoading = false; });
  }));
  teardown.signal.addEventListener("abort", () => symbolPicker?.close(), { once: true });

  group(insert, "ribbon.links");
  const insLinkBtn = inserts(btn(ICONS.link, "ribbon.insertRemoveHyperlink", () => {}));
  insLinkBtn.addEventListener("click", () => linkDialog(insLinkBtn));
  group(insert, "ribbon.groupControls");
  btn(ICONS.sdtText, "ribbon.richTextControl", () => {
    // A selected image is an object selection (no text caret), so route it to the
    // image-wrapping command; otherwise wrap the text selection/caret as before.
    const imgId = editor.getSelectedObjectProps()?.kind === "image" ? editor.getSelectedObject() : null;
    if (imgId) {
      editor.dispatch(wrapImageInContentControl(imgId, "richText", { alias: "Text" }));
      // Keep the image selected so the new control frame is visible — don't refocus
      // the doc (which would drop the object selection).
    } else {
      behindObject();
      editor.dispatch(insertContentControl("richText", { alias: "Text" }));
      editor.focus();
    }
  });
  inserts(btn(ICONS.sdtCheckbox, "ribbon.checkBoxControl", () => {
    editor.dispatch(insertContentControl("checkbox", { alias: "Check Box" }));
    editor.focus();
  }));
  inserts(btn(ICONS.sdtDropdown, "ribbon.dropDownListContentControl", () => {
    showInputDialog({
      surfaces,
      title: say("ribbon.dropDownList"),
      label: say("ribbon.listItems"),
      // They go into the document, so they are in its language.
      initial: isUkrainian(editor.getDocument()) ? "Так, Ні, Не стосується" : "Yes, No, N/A",
      okLabel: say("common.insert"),
      validate: (v) => (v.split(",").some((s) => s.trim().length > 0) ? null : say("ribbon.enterAtLeastOneItem")),
      onSubmit: (raw) => {
        const listItems = raw
          .split(",")
          .map((s) => s.trim())
          .filter((s) => s.length > 0)
          .map((s) => ({ display: s, value: s }));
        editor.dispatch(insertContentControl("dropDown", { alias: "Drop-Down List", listItems }));
        editor.focus();
      },
    });
  }));
  inserts(btn(ICONS.sdtDate, "ribbon.datePickerContentControl", () => {
    editor.dispatch(insertContentControl("date", { alias: "Date", dateFormat: "M/d/yyyy" }));
    editor.focus();
  }));
  enable(
    btn(ICONS.sdtProps, "ribbon.controlProperties", () => {
      if (!editor.inspectContentControl()) showNotice(say("ribbon.placeTheCaretInsideAContent"), "info");
    }),
    (f) => f.inContentControl,
    say("ribbon.placeTheCaretInAContent"),
  );
  enable(
    btn(ICONS.sdtRemove, "ribbon.removeControl", () => {
      const id = editor.activeContentControlId();
      if (id) editor.dispatch(removeContentControl(id, false));
      // Don't force focus to the doc — that would drop an active image selection.
    }),
    (f) => f.inContentControl,
    say("ribbon.placeTheCaretInAContent"),
  );

  // ===== Layout tab ========================================================
  const layout = tab("layout", say("ribbon.tabLayout"));
  group(layout, "ribbon.pageSetup");
  // It knows neither watermarks nor the format of page numbers, and would lose them.
  const isOldServer = (): boolean => sync !== null && sync.serverProtocol < 2;
  const openPageLayout = (columns: boolean): void => {
    if (pageLayoutDlg) { pageLayoutDlg.close(); pageLayoutDlg = null; return; }
    withPageLayout(({ showPageLayout }) => {
      if (!teardown.signal.aborted) pageLayoutDlg = showPageLayout({ surfaces, editor, columns, oldServer: isOldServer(), onClose: () => { pageLayoutDlg = null; editor.focus(); } });
    });
  };
  btn(ICONS.pageSetup, "ribbon.pageLayout", () => openPageLayout(false));
  const columnsBtn = btn(ICONS.columns, "ribbon.columns", () => menuUnder(columnsBtn, columnsMenu(editor, () => openPageLayout(true))), true);
  // Putting one in counts as using it, taking one out doesn't.
  const useWatermark = (cmd: Command): void => features.using("watermark", () => editor.getDocument(), () => editor.dispatch(cmd));
  let watermarkDialogOpen = false;
  const openWatermarkDialog = (): void => {
    if (watermarkDialogOpen) return;
    withWatermarkDialog(({ showWatermarkDialog }) => {
      if (teardown.signal.aborted) return;
      watermarkDialogOpen = true;
      showWatermarkDialog({
        surfaces,
        editor: { getDocument: () => editor.getDocument(), dispatch: useWatermark, focus: () => editor.focus() },
        fonts: toolbarFonts(config.fonts),
        onClose: () => { watermarkDialogOpen = false; },
      });
    });
  };
  const watermarkBtn = featured("watermark", btn(ICONS.watermark, "ribbon.watermark", () => menuUnder(watermarkBtn, features.menu(watermarkMenu(editor, useWatermark, openWatermarkDialog, !isOldServer()))), true), () => !!editor.getDocument().watermark);
  if (config.organizePages) {
    group(layout, "ribbon.groupPages");
    btn(ICONS.organizePages, "ribbon.organizePages", () => openOrganize());
  }

  // ===== References tab ====================================================
  // What a paper needs: contents, notes, sources, and captions.
  const references = tab("references", say("ribbon.tabReferences"));
  group(references, "ribbon.contents");
  inserts(btn(ICONS.toc, "ribbon.insertContents", insertContents), true);
  btn(ICONS.tocRefresh, "ribbon.updateContents", () => editor.openContentsUpdate());
  const numberHeadingsBtn = featured("captions", btn(ICONS.numberHeadings, "ribbon.numberHeadings", () => {
    const now = headingNumberingOf(editor.getDocument());
    const way = (label: string, kind: Parameters<typeof setHeadingNumberingCmd>[0]) => ({
      label, current: now === kind,
      onClick: () => {
        const number = (): void => editor.dispatch(setHeadingNumberingCmd(kind));
        if (kind === "none") number();
        else features.using("captions", () => editor.getDocument(), number);
        editor.focus();
      },
    });
    menuUnder(numberHeadingsBtn, menu([
      way(say("ribbon.noNumbers"), "none"),
      way("1,  1.1,  1.1.1", "decimal"),
      way("I.,  A.,  1.", "outline"),
      way(say("ribbon.numberedChapters"), "chapter"),
    ]));
  }, true));
  group(references, "ribbon.captions", "captions");
  btn(ICONS.caption, "ribbon.insertCaption", () => editor.openCaptionDialog());
  inserts(btn(ICONS.captionList, "ribbon.listOfFiguresTablesOrEquations", () => editor.openCaptionListDialog()), true);
  inserts(btn(ICONS.crossReference, "ribbon.crossReference", () => editor.openCrossReferenceDialog()));
  group(references, "ribbon.groupNotes");
  inserts(txtBtn("ab¹", "ribbon.footnoteKey", () => {
    editor.dispatch(insertFootnoteCmd());
    editor.focus();
  }, "font-size:11px;"));
  inserts(txtBtn("abⁱ", "ribbon.endnoteKey", () => {
    editor.dispatch(insertEndnoteCmd());
    editor.focus();
  }, "font-size:11px;"));

  group(references, "ribbon.groupCitations", "citations");
  const mayCite = (): boolean => editor.getMode() !== "view" && takesCitations();
  const noCiting = say("ribbon.cantCiteNow");
  enable(inserts(bigBtn(ICONS.cite, "ribbon.citation", "ribbon.citationKey", () => editor.openCitation())), mayCite, noCiting);
  const citeRows = el("div", "rib-rows");
  controls.appendChild(citeRows);
  const citeRow = (): void => {
    controls = el("div", "rib-row");
    citeRows.appendChild(controls);
  };
  citeRow();
  const citeStyle = select("ribbon.citationStyle", 190);
  citeStyle.setAttribute("aria-label", say("ribbon.citationStyle"));
  citeStyle.addEventListener("change", () => {
    editor.dispatch(setCitationStyleCmd(citeStyle.value as CitationStyleId));
    editor.focus();
  });
  let citeStyleShown: string | undefined;
  syncCiteStyle = () => {
    const doc = editor.getDocument();
    const id = styleOf(runtime.citations ?? {}, doc);
    citeStyle.disabled = !mayCite();
    if (id === citeStyleShown) return;
    citeStyleShown = id;
    citeStyle.replaceChildren();
    for (const s of stylesFor(runtime.citations ?? {}, doc)) opt(citeStyle, s.id, say(`common.style.${s.id}`));
    citeStyle.value = id;
  };
  citeRow();
  const wideBtn = (icon: string, caption: Label, label: Label, run: () => void): HTMLButtonElement => {
    const b = enable(btn(`${icon}<span></span>`, label, run), mayCite, noCiting);
    b.lastElementChild!.textContent = say(caption);
    b.style.cssText = "width:auto;gap:4px;padding:0 6px;";
    return b;
  };
  wideBtn(ICONS.sources, "ribbon.sources", "ribbon.sourcesTip", () => editor.openSources());
  const bibliographyBtn = wideBtn(ICONS.bibliography, "ribbon.bibliography", "ribbon.bibliographyTip", () => {
    editor.insertBibliography();
    editor.focus();
  });
  inserts(bibliographyBtn, true);
  // ===== Mailings tab ======================================================
  // One letter to many people. All of it is loaded with the first click.
  const mailingsTab = tab("mailings", say("ribbon.tabMailings"));
  let loadingMailings: Promise<Mailings> | undefined;
  const withMailings = (use: (m: Mailings) => void) => (): void => {
    loadingMailings ??= import("./mailMerge/mailings").then(({ createMailings }) => createMailings({
      root: shell.root, surfaces, editor: () => editor, mount: mountReadonly, document: () => bakeReview(editor.getDocument(), editor.getReview(), "reject"), name: currentDocBaseName,
      openMenu: (items) => menuUnder(mergeFieldBtn, menu(items)),
      fonts: config.fonts, cjk: config.cjk, notice: (text) => showNotice(text, "info"), missing: sayWhatIsMissing,
      save: (letters, name) => { downloadBlob(letters, name); features.used("mailMerge"); },
    })).catch((e: unknown) => {
      loadingMailings = undefined; // another click tries again
      throw e;
    });
    loadingMailings.then((m) => {
      if (teardown.signal.aborted) return;
      mailMergeChanged = m.changed;
      use(m);
    }).catch((e: unknown) => showNotice(say("ribbon.couldNotOpenThis", { why: e instanceof Error ? e.message : String(e) }), "warning"));
  };
  const canType = (): boolean => editor.getMode() !== "view";
  group(mailingsTab, "ribbon.lettersTo", "mailMerge");
  bigBtn(ICONS.recipients, "ribbon.recipients", "ribbon.recipientsTip", withMailings((m) => m.recipients()));
  group(mailingsTab, "ribbon.groupWrite", "mailMerge");
  const mergeFieldBtn = enable(bigBtn(ICONS.mergeField, "ribbon.insertField", "ribbon.insertFieldTip", withMailings((m) => m.insertField()), true), canType, say("ribbon.cantChangeNow"));
  enable(bigBtn(ICONS.mergeRule, "ribbon.rule", "ribbon.ruleTip", withMailings((m) => m.rule())), canType, say("ribbon.cantChangeNow"));
  group(mailingsTab, "ribbon.finish", "mailMerge");
  bigBtn(ICONS.mergePreview, "ribbon.preview", "ribbon.previewTip", withMailings((m) => m.preview()));
  bigBtn(ICONS.mergeFinish, "ribbon.finishButton", "ribbon.finishTip", withMailings((m) => m.finish()));

  // ===== Review tab ========================================================
  const reviewTab = tab("review", say("ribbon.tabReview"));
  group(reviewTab, "ribbon.comments");
  const newCommentBtn = txtBtn(say("ribbon.newComment"), "ribbon.newCommentKey", () => editor.startComment());
  const goToComment = (direction: 1 | -1) => (): void => {
    showReview("comments"); // where what it says can be read
    editor.goToReview("comment", direction);
    editor.focus();
  };
  const commentBtns = [btn(ICONS.commentPrev, "ribbon.previousComment", goToComment(-1)), btn(ICONS.commentNext, "ribbon.nextComment", goToComment(1))];
  btn(ICONS.reviewPane, "ribbon.reviewPane", () => toggleReview());
  group(reviewTab, "ribbon.suggestions");
  const settle = (accept: boolean) => (): void => {
    editor.settleSuggestion(accept);
    editor.focus();
  };
  const settleBtns = [btn(ICONS.suggestionAccept, "ribbon.acceptAndGoToTheNext", settle(true)), btn(ICONS.suggestionReject, "ribbon.rejectAndGoToTheNext", settle(false))];
  const goToSuggestion = (direction: 1 | -1) => (): void => {
    editor.goToReview("suggestion", direction);
    editor.focus();
  };
  const suggestionBtns = [btn(ICONS.suggestionPrev, "ribbon.previousSuggestion", goToSuggestion(-1)), btn(ICONS.suggestionNext, "ribbon.nextSuggestion", goToSuggestion(1))];
  refreshReviewButtons = (): void => {
    const { suggestions, threads } = editor.getReview();
    const viewing = editor.getMode() === "view";
    newCommentBtn.disabled = viewing && access !== "comment";
    languageBtn.disabled = viewing;
    spellingBtn.disabled = viewing || !fromHost.spellcheck;
    // Neither is for someone who may only comment.
    languageBtn.style.display = access === "comment" ? "none" : "";
    spellingBtn.style.display = fromHost.spellcheck && access !== "comment" ? "" : "none";
    for (const b of commentBtns) b.disabled = !threads.some((t) => t.status === "open");
    for (const b of suggestionBtns) b.disabled = suggestions.length === 0;
    for (const b of settleBtns) b.disabled = viewing || suggestions.length === 0;
  };
  group(reviewTab, "ribbon.proofing");
  /** What is selected, or else the caret's paragraph. */
  const proofingRanges = (): Ranges => {
    const ranges = editor.getSelectedRanges().filter((r) => r.end > r.start);
    if (ranges.length > 0) return ranges;
    const caret = editor.getSelection()?.focus;
    const para = caret && blockById(editor.getDocument(), caret.blockId);
    return para ? [{ para, start: 0, end: Infinity }] : [];
  };
  const openLanguage = (): void => {
    const current = proofingOf(proofingRanges());
    if (!current) return void showNotice(say("ribbon.selectTheTextToSetThe"));
    void import("./ui/languageDialog").then(({ showLanguageDialog }) => {
      if (teardown.signal.aborted) return;
      showLanguageDialog({
        surfaces,
        current,
        selected: editor.getSelectedRanges().some((r) => r.end > r.start),
        likely: [...languagesOf(editor.getDocument()), ...navigator.languages.filter((l) => l.includes("-")), "en-US", "en-GB"],
        spellcheck: fromHost.spellcheck !== null,
        onApply: (change) => editor.dispatch(setProofing(proofingRanges(), change)),
        onClose: () => editor.focus(),
      });
    });
  };
  const spellingBtn = btn(ICONS.spelling, "ribbon.spellingKey", () => editor.nextMistake());
  const languageBtn = btn(ICONS.language, "ribbon.languageOfTheText", () => openLanguage());
  btn(ICONS.wordCount, "ribbon.wordCount", () => openWordCount());
  refreshReviewButtons();
  group(reviewTab, "ribbon.compare", "compare");
  const compareFile = (): void => {
    const input = el("input");
    input.type = "file";
    input.accept = ".docx";
    input.addEventListener("change", () => {
      const file = input.files?.[0];
      if (file) void compareWith(file).catch(reportCompare);
    });
    input.click();
  };
  const compareBtn = bigBtn(ICONS.compare, "ribbon.compare", "ribbon.compareTip", () => {
    if (!collabId || !rights.history) return compareFile();
    menuUnder(compareBtn, menu([
      { label: say("ribbon.withAWordFile"), onClick: compareFile },
      { label: say("ribbon.withAnEarlierVersion"), onClick: () => showVersions() },
    ]));
  });

  // ===== Table Tools — contextual tab (only while the caret is in a table) ==
  const tableTab = tab("table", say("ribbon.tableTools"), undefined, (f) => f.inTable);
  group(tableTab, "ribbon.rowsColumns");
  btn(ICONS.rowAbove, "ribbon.insertRowAbove", () => editor.dispatch(insertTableRowCmd("above")));
  btn(ICONS.rowBelow, "ribbon.insertRowBelow", () => editor.dispatch(insertTableRowCmd("below")));
  btn(ICONS.colLeft, "ribbon.insertColumnLeft", () => editor.dispatch(insertTableColumnCmd("left")));
  btn(ICONS.colRight, "ribbon.insertColumnRight", () => editor.dispatch(insertTableColumnCmd("right")));
  btn(ICONS.deleteRow, "ribbon.deleteRow", () => editor.dispatch(deleteTableRowCmd()));
  btn(ICONS.deleteCol, "ribbon.deleteColumn", () => editor.dispatch(deleteTableColumnCmd()));
  btn(ICONS.deleteTable, "ribbon.deleteTable", () => editor.dispatch(deleteTableCmd()));
  group(tableTab, "ribbon.groupMerge");
  btn(ICONS.mergeCells, "ribbon.mergeCells", () => editor.dispatch(mergeCellsCmd()));
  btn(ICONS.unmergeCells, "ribbon.unmergeCell", () => editor.dispatch(unmergeCellCmd()));
  group(tableTab, "ribbon.size");
  const autofitBtn = txtBtn(say("ribbon.autofit"), "ribbon.autofitTip", () => {}, "", true);
  autofitBtn.addEventListener("click", () => {
    // Tick the active mode (resolved against the table the caret is in right now).
    const tbl = tableAtSelection({ doc: editor.getDocument(), selection: editor.getSelection() });
    const cur = tbl?.widthMode ?? "fixed";
    const pref = tbl?.preferredWidth;
    const curAlign = tbl?.align ?? "left";
    const fit = (text: string, mode: "fixed" | "autofitContents" | "autofitWindow") => ({
      label: text, current: cur === mode,
      onClick: () => { editor.dispatch(setTableWidthModeAtSelectionCmd(mode)); editor.focus(); },
    });
    const widthItem = (text: string, value: number | null) => ({
      label: text, current: value === null ? !pref : pref?.type === "pct" && Math.round(pref.value) === value,
      onClick: () => {
        editor.dispatch(setTablePreferredWidthAtSelectionCmd(value === null ? null : { type: "pct", value }));
        editor.focus();
      },
    });
    const alignItem = (text: string, a: "left" | "center" | "right") => ({
      label: text, current: curAlign === a,
      onClick: () => { editor.dispatch(setTableAlignAtSelectionCmd(a)); editor.focus(); },
    });
    menuUnder(
      autofitBtn,
      menu([
        fit(say("ribbon.autofitToContents"), "autofitContents"),
        fit(say("ribbon.autofitToWindow"), "autofitWindow"),
        fit(say("ribbon.fixedColumnWidth"), "fixed"),
        widthItem(say("ribbon.width25"), 25),
        widthItem(say("ribbon.width50"), 50),
        widthItem(say("ribbon.width75"), 75),
        widthItem(say("ribbon.widthFull"), null),
        alignItem(say("ribbon.tableLeft"), "left"),
        alignItem(say("ribbon.tableCenter"), "center"),
        alignItem(say("ribbon.tableRight"), "right"),
      ]),
    );
  });

  // ===== View tab ==========================================================
  const view = tab("view", say("ribbon.tabView"));
  group(view, "ribbon.navigator");
  let outlineToggle = (): void => {};
  // One Navigator (row 17): the rail switches Headings/Pages/Objects/Marks. These
  // two are just shortcuts to open it (on Headings, or on the Marks/bookmarks tab).
  const outlineBtn = btn(ICONS.outline, "ribbon.navigatorTip", () => outlineToggle());
  btn(ICONS.bookmark, "ribbon.bookmarksTip", () => toggleBookmarks());
  const rulerBtn = btn(ICONS.ruler, "ribbon.horizontalRuler", () => rulerBtn.classList.toggle("active", toggleRuler()));
  rulerBtn.classList.toggle("active", showHRuler);
  const vrulerBtn = btn(ICONS.rulerV, "ribbon.verticalRuler", () => vrulerBtn.classList.toggle("active", toggleVRuler()));
  vrulerBtn.classList.toggle("active", showVRuler);
  const gridBtn = btn(ICONS.grid, "ribbon.showGrid", () => {
    gridView.show = !gridView.show;
    editor.setShowGrid(gridView.show);
    gridBtn.classList.toggle("active", gridView.show);
  });
  gridBtn.classList.toggle("active", gridView.show);
  const snapBtn = btn(ICONS.snap, "ribbon.snapToGrid", () => {
    gridView.snap = !gridView.snap;
    editor.setSnapToGrid(gridView.snap);
    snapBtn.classList.toggle("active", gridView.snap);
  });
  snapBtn.classList.toggle("active", gridView.snap);
  const gridSpacingSel = select("ribbon.gridSpacing", 92);
  for (const [px, label] of [
    [12, say("ribbon.grid8")],
    [24, say("ribbon.grid4")],
    [48, say("ribbon.grid2")],
  ] as [number, string][]) {
    opt(gridSpacingSel, String(px), label);
  }
  gridSpacingSel.value = String(gridView.spacingPx);
  gridSpacingSel.addEventListener("change", () => {
    gridView.spacingPx = Number(gridSpacingSel.value);
    editor.setGridSpacing(gridView.spacingPx);
  });
  marksToggleBtn();
  if (online) btn(ICONS.activity, "ribbon.activityTip", () => toggleActivity()).classList.add("cw-history-btn");

  // ===== Developer tab (develop mode only) =================================
  // Gated on the `develop` config flag: the tab only EXISTS when the embedder
  // opts in, and even then nothing dev-related runs until the developer clicks
  // "Inspect document tree" to open the floating Document-tree inspector.
  if (config.develop) {
    const dev = tab("developer", say("ribbon.tabDeveloper"));
    group(dev, "ribbon.groupInspect");
    const toggleDevPanel = (): void => {
      if (devPanel) { devPanel.close(); return; } // toggle: a second click closes it
      withDevPanel(openDevPanel);
    };
    const openDevPanel = ({ showDevPanel }: typeof import("./ui/devPanel")): void => {
      if (teardown.signal.aborted) return;
      devPanel = showDevPanel({
        editor,
        setDocument: (next) => replaceDocument(next),
        onClose: () => {
          devPanel = null;
          refreshDevPanel = () => {};
          inspectorHoverSink = () => {};
          inspectorProbeSink = () => {};
          closeDevPanel = () => {};
          devBtn.classList.remove("active");
          surfaces.focusText(devBtn);
        },
      });
      refreshDevPanel = () => devPanel?.refresh();
      inspectorHoverSink = (blockId) => devPanel?.highlightNode(blockId);
      inspectorProbeSink = (probe) => devPanel?.setProbe(probe);
      closeDevPanel = () => devPanel?.close();
      devBtn.classList.add("active");
    };
    const devBtn = btn(
      ICONS.devtools + "<span></span>",
      "ribbon.inspectTreeTip",
      toggleDevPanel,
    );
    devBtn.lastElementChild!.textContent = say("ribbon.inspectTree");
    devBtn.style.cssText = "width:100%;justify-content:flex-start;gap:4px;";

    // Reverse builder: emit DocumentBuilder TypeScript that reconstructs the
    // current document, so a visually-authored doc becomes an editable code
    // template. Develop-mode only — a developer-facing tool.
    const codeBtn = btn(
      ICONS.devtools + "<span></span>",
      "ribbon.exportCodeTip",
      () => {
        try {
          const { code, uncovered } = emitBuilderCode(editor.getDocument());
          const url = URL.createObjectURL(new Blob([code], { type: "text/plain;charset=utf-8" }));
          const a = el("a");
          a.href = url;
          a.download = "template.ts";
          a.click();
          setTimeout(() => URL.revokeObjectURL(url), 1000);
          if (uncovered.length > 0) {
            console.warn("[export-builder-code] fields not expressible via the fluent API:", uncovered);
            showNotice(say("ribbon.codeExportedPartly", { count: uncovered.length }), "warning");
          } else {
            showNotice(say("ribbon.codeExported"), "info");
          }
        } catch (err) {
          console.error("[export-builder-code] failed", err);
          showNotice(say("ribbon.codeNotExported"), "warning");
        }
      },
    );
    codeBtn.lastElementChild!.textContent = say("ribbon.exportCode");
    codeBtn.style.cssText = "width:100%;justify-content:flex-start;gap:4px;";
  }

  // ---- Review controls live in the ribbon HEADER (right of the tab strip,
  //      by the collapse button) so the mode switch + pane toggle are reachable
  //      from any tab — not buried inside the View tab.
  const MODE_LABELS: Array<[EditMode, string]> = [["edit", say("ribbon.groupEditing")], ["suggest", say("ribbon.suggesting")], ["view", say("ribbon.viewing")]];
  const headerReview = el("div", "cw-header-review");
  const modeSel = el("select", "cw-mode-select");
  modeSel.title = say("ribbon.editingMode");
  const buildModes = (): void => {
    const allowed: EditMode[] | undefined = accessOpts().allowedModes ?? runtime.allowedModes;
    modeSel.replaceChildren(
      ...MODE_LABELS.filter(([v]) => !allowed || allowed.includes(v)).map(([v, l]) => new Option(l, v)),
    );
    modeSel.value = editor.getMode();
    // Their tabs come and go with the right to change the text.
    if ((access === "comment") !== commenting && tabButtons.has("home")) showTab("home");
    commenting = access === "comment";
  };
  let commenting = access === "comment";
  buildModes();
  modeSel.addEventListener("change", () => {
    if (!editor.setMode(modeSel.value as EditMode)) modeSel.value = editor.getMode(); // rejected → revert
    editor.focus();
  });
  syncMode = (): void => {
    modeSel.value = editor.getMode();
  };
  refreshModes = buildModes;
  const inspectorBtn = el("button", "cw-header-btn cw-header-inspect");
  inspectorBtn.textContent = say("ribbon.inspector");
  inspectorBtn.title = say("ribbon.inspectorTip");
  inspectorBtn.addEventListener("mousedown", (e) => e.preventDefault());
  inspectorBtn.addEventListener("click", () => toggleInspector());
  const reviewBtn = el("button", "cw-header-btn");
  reviewBtn.textContent = say("ribbon.tabReview");
  reviewBtn.title = say("ribbon.reviewButtonTip");
  reviewBtn.addEventListener("mousedown", (e) => e.preventDefault());
  reviewBtn.addEventListener("click", () => toggleReview());
  headerReview.append(modeSel, inspectorBtn, reviewBtn);
  // Tab-strip overflow (critique R3): when the tabs don't fit, this button appears
  // and opens a menu of them, so Table/View/Developer never silently vanish.
  const tabOverflowBtn = el("button", "rib-tab-overflow");
  tabOverflowBtn.textContent = "⋯";
  tabOverflowBtn.title = say("ribbon.moreTabs");
  tabOverflowBtn.style.display = "none";
  tabOverflowBtn.addEventListener("mousedown", (e) => e.preventDefault());
  tabOverflowBtn.addEventListener("click", () => {
    const items: { label: string; onClick: () => void }[] = [];
    for (const [id, b] of tabButtons) {
      if (getComputedStyle(b).display === "none") continue; // contextual, or not for this person
      items.push({ label: b.textContent ?? id, onClick: () => showTab(id) });
    }
    menuUnder(tabOverflowBtn, menu(items));
  });
  tabsBar.appendChild(tabOverflowBtn); // row 2 (tabs) — its own overflow control
  identRow.appendChild(headerReview); // row 1, right side (margin-left:auto pins it)

  // ---- Document identity + live save state (pinned top-left of the ribbon) ---
  // Answers "what is this file, and is my work safe?" without opening a menu.
  // The model has no title field, so the title is presentational: an explicit
  // `documentTitle`, else the opened .docx filename, else "Untitled document".
  const docIdent = el("div", "cw-doc-ident");
  const titleEl = el("span", "cw-doc-title");
  const saveWrap = el("span", "cw-save");
  const saveDot = el("span", "cw-save-dot");
  const saveText = el("span", "cw-save-text");
  saveWrap.append(saveDot, saveText);
  docIdent.append(titleEl, saveWrap);
  identRow.insertBefore(docIdent, headerReview); // leftmost of the identity row

  // ---- Import fidelity badge (Move 3): the moat made visible — but only its
  // WARNING half. "⚠ N notes" appears when a .docx import preserved-but-adapted
  // something, expanding to a plain-language list. A clean import (or no import at
  // all) shows NOTHING: the badge is not in the DOM, so it doesn't even occupy
  // header width. The old permanent "✓ Word-faithful" success state was dropped by
  // design — a standing success indicator asserts the default assumption still
  // holds, which trains the eye to ignore this region and makes the warning state
  // less noticeable, not more (and it was unearned for never-imported documents).
  const fidelityBtn = el("button", "cw-fidelity");
  fidelityBtn.type = "button";
  fidelityBtn.setAttribute("aria-haspopup", "true");
  fidelityBtn.setAttribute("aria-expanded", "false");
  // NOT appended here — refreshFidelity attaches it only in the warning state.
  let fidelitySurface: SurfaceHandle | null = null;
  let fidelityPanelEl: HTMLElement | null = null;
  let fidelityOutside: ((e: MouseEvent) => void) | null = null;
  const closeFidelityPanel = (): void => {
    if (fidelityOutside) { window.removeEventListener("mousedown", fidelityOutside, true); fidelityOutside = null; }
    fidelitySurface?.release();
    fidelitySurface = null;
    fidelityPanelEl?.remove();
    fidelityPanelEl = null;
    fidelityBtn.setAttribute("aria-expanded", "false");
  };
  // The panel lives on document.body, so destroy() with it open would strand the
  // node, its capture-phase listener and its surface-stack entry. Closing on abort
  // clears all three at once.
  teardown.signal.addEventListener("abort", () => closeFidelityPanel(), { once: true });
  const openFidelityPanel = (): void => {
    // The badge only exists in the warning state, so the panel is only ever opened
    // with warnings present — the old "✓ Word-faithful" clean-state branch is gone.
    const warnings = importWarnings ?? [];
    const n = warnings.length;
    if (n === 0) return;
    const panel = el("div", "cw-fidelity-panel");
    const head = el("div", "cw-fidelity-head");
    head.textContent = say("panels.adapted", { n });
    const sub = el("div", "cw-fidelity-sub");
    sub.textContent =
      say("panels.adaptedNote");
    panel.append(head, sub);
    const ul = el("ul", "cw-fidelity-list");
    for (const w of warnings) {
      const li = el("li");
      li.textContent = w;
      ul.append(li);
    }
    panel.append(ul);
    const r = fidelityBtn.getBoundingClientRect();
    panel.style.left = `${Math.round(Math.min(r.left, window.innerWidth - 340))}px`;
    panel.style.top = `${Math.round(r.bottom + 5 - zeroOfFixed())}px`;
    markLanguage(panel);
    document.body.append(panel);
    fidelityPanelEl = panel;
    fidelityBtn.setAttribute("aria-expanded", "true");
    fidelitySurface = surfaces.open({ el: panel, close: closeFidelityPanel, kind: "overlay" });
    // Deferred a tick so the opening click doesn't immediately self-close.
    fidelityOutside = (e: MouseEvent): void => {
      const t = e.target as Node;
      if (panel.contains(t) || fidelityBtn.contains(t)) return;
      closeFidelityPanel();
    };
    // The abort check covers a destroy() landing inside this tick, which would
    // otherwise register the listener after teardown had already run.
    setTimeout(() => {
      if (fidelityOutside && !teardown.signal.aborted) window.addEventListener("mousedown", fidelityOutside, true);
    }, 0);
  };
  fidelityBtn.addEventListener("click", () => {
    if (fidelityPanelEl) closeFidelityPanel();
    else openFidelityPanel();
  });
  refreshFidelity = (): void => {
    const n = importWarnings ? importWarnings.length : 0;
    // Clean import or no import at all → render nothing (detach the element so it
    // occupies no header width). Only the warning state is ever visible.
    if (n === 0) {
      fidelityBtn.remove();
      if (fidelityPanelEl) closeFidelityPanel();
      return;
    }
    if (!fidelityBtn.isConnected) docIdent.append(fidelityBtn);
    fidelityBtn.className = "cw-fidelity notes";
    fidelityBtn.textContent = say("panels.notes", { n });
    fidelityBtn.title = say("panels.notesTip", { n });
    if (fidelityPanelEl) { closeFidelityPanel(); } // stale content — reopen on demand
  };
  refreshFidelity(); // initial state: no import yet → nothing rendered

  // Where does a save actually go? Host pipeline > online autosync > nowhere.
  // (A backend saves nothing until the document has been shared to it.)
  const saveTargetNow = (): "host" | "online" | "none" => (runtime.onSave ? "host" : sync ? "online" : "none");
  let docTitle = runtime.documentTitle?.trim() || saySaving("saving.untitled");
  let savedHead = editor.getChangeHead(); // "clean" baseline (changes recorded since load)
  let lastSavedAt: number | null = null;
  let lastDownloadAt: number | null = null;
  let saving = false;

  const stripExt = (n: string): string => n.replace(/\.[^.]+$/, "").trim() || n;
  const fmtTime = (ts: number): string => new Date(ts).toLocaleTimeString(chosenLocale(), { hour: "2-digit", minute: "2-digit" });
  const isDirty = (): boolean => editor.getChangeHead() !== savedHead;
  const applyTitle = (): void => {
    titleEl.textContent = docTitle;
    titleEl.title = docTitle;
  };

  refreshSaveState = (): void => {
    const saveTarget = saveTargetNow();
    const dirty = isDirty();
    let cls: string;
    let text: string;
    let tip: string;
    if (saving) {
      cls = "saving"; text = saySaving("saving.saving"); tip = saySaving("saving.savingTip");
    } else if (saveTarget === "online") {
      ({ cls, text, tip } = onlineBadge(sync!.status()));
    } else if (saveTarget === "host") {
      if (dirty) { cls = "dirty"; text = saySaving("saving.unsaved"); tip = saySaving("saving.unsavedTip"); }
      else if (lastSavedAt != null) { cls = "saved"; text = saySaving("saving.savedAt", { time: fmtTime(lastSavedAt) }); tip = saySaving("saving.savedTip"); }
      else { cls = "clean"; text = saySaving("saving.nothingUnsaved"); tip = saySaving("saving.pressToSave"); }
    } else {
      // "none": nothing persists this session — be honest, never claim "Saved".
      if (dirty) { cls = "dirty"; text = saySaving("saving.unsaved"); tip = saySaving("saving.noStorage"); }
      else if (lastDownloadAt != null) { cls = "clean"; text = saySaving("saving.copyAt", { time: fmtTime(lastDownloadAt) }); tip = saySaving("saving.copyTip"); }
      else { cls = "clean"; text = saySaving("saving.notStored"); tip = saySaving("saving.noStorage"); }
    }
    // The server saves by itself, and pressing it would do nothing but when that fails: then
    // it downloads a copy.
    saveQat.classList.toggle("cw-off", saveTarget === "online" && !offersCopy(sync!.status()));
    saveDot.className = "cw-save-dot " + cls;
    saveText.textContent = text;
    saveWrap.title = tip;
  };
  resetSaveBaseline = (): void => {
    savedHead = editor.getChangeHead();
    lastSavedAt = null;
    lastDownloadAt = null;
    refreshSaveState();
  };
  setDocTitle = (title: string): void => {
    docTitle = title.trim() || saySaving("saving.untitled");
    applyTitle();
  };
  setDocTitleFromFile = (name: string | null): void => {
    if (name) setDocTitle(stripExt(name));
  };
  // Downloaded exports are named after the document title (filesystem-safe).
  currentDocBaseName = (): string => docTitle.replace(/[\\/:*?"<>|]+/g, "_").trim() || "document";

  // The indicator is also the way out it describes: retry, or keep a copy.
  saveWrap.addEventListener("click", () => {
    if (saveTargetNow() === "online") void triggerSave();
  });

  // Ctrl+S / Cmd+S — bound so the browser's "Save page" dialog never fires. With
  // a host onSave it saves through that pipeline; offline it downloads a .docx
  // copy; online it's already autosynced, so it just re-affirms the state.
  const triggerSave = async (): Promise<void> => {
    if (saving) return;
    const saveTarget = saveTargetNow();
    // Online edits save themselves. When they can't, a copy is the way to keep them.
    if (saveTarget === "online" && !offersCopy(sync!.status())) return sync!.retryNow();
    saving = true;
    refreshSaveState();
    try {
      // Only re-baseline on a real save: exportAs reports failures rather than
      // throwing, so awaiting it alone would flip the indicator to "Saved" over an
      // export that never wrote anything — the exact state this widget exists to warn about.
      if (await exportAs("docx")) { // honors runtime.onSave; else triggers the .docx download
        savedHead = editor.getChangeHead();
        if (saveTarget === "host") lastSavedAt = Date.now();
        else lastDownloadAt = Date.now();
      }
    } catch (e) {
      console.error("[save]", e);
    } finally {
      saving = false;
      refreshSaveState();
    }
  };
  window.addEventListener(
    "keydown",
    (e) => {
      if (!(e.ctrlKey || e.metaKey) || e.altKey || !keyMatches("s", e) || !surfaces.ownsEvent(e)) return;
      e.preventDefault(); // suppress the browser Save-Page dialog in every mode
      void triggerSave();
    },
    { signal: teardown.signal },
  );
  applyTitle();

  // ---- Quick-access toolbar: undo / redo / save, always visible on any tab ---
  // Undo & Redo are the two most-used commands in any editor; burying them in
  // the File tab (critique C1) put them two clicks deep and invisible from the
  // default tab. Surface them (plus Save) right after the document title.
  const qat = el("div", "cw-qat");
  const qatBtn = (icon: string, title: string, onClick: () => void): HTMLButtonElement => {
    const b = el("button", "cw-qat-btn");
    b.innerHTML = icon;
    b.title = title;
    b.addEventListener("mousedown", (e) => e.preventDefault()); // keep editor focus
    b.addEventListener("click", () => {
      onClick();
      editor.focus();
    });
    qat.appendChild(b);
    return b;
  };
  const undoQat = qatBtn(ICONS.undo, say("ribbon.undoKey"), () => editor.undo());
  const redoQat = qatBtn(ICONS.redo, say("ribbon.redoKey"), () => editor.redo());
  const saveQat = qatBtn(ICONS.save, say("ribbon.saveKey"), () => void triggerSave());
  refreshSaveState();
  identRow.insertBefore(qat, headerReview); // identity row: right after the title/save cluster
  // Grey undo/redo when the stack is empty (kept live via syncQat, below).
  syncQat = (): void => {
    undoQat.disabled = !editor.canUndo();
    redoQat.disabled = !editor.canRedo();
  };

  group(view, "ribbon.zoom");
  txtBtn("−", "ribbon.zoomOut", () => editor.setZoom(editor.getZoom() / config.behavior.zoomStep), "font-size:15px;");
  const zoomSel = select("ribbon.zoomLevel", 66);
  for (const z of [0.5, 0.75, 1, 1.25, 1.5, 2, 3]) opt(zoomSel, String(z), `${Math.round(z * 100)}%`);
  zoomSel.value = "1";
  zoomSel.addEventListener("change", () => editor.setZoom(parseFloat(zoomSel.value)));
  txtBtn("+", "ribbon.zoomIn", () => editor.setZoom(editor.getZoom() * config.behavior.zoomStep), "font-size:15px;");

  // ---- Activity panel (who created/edited, when) — online only ------------
  if (online) {
    const panel = el("div");
    panel.className = "cw-float-drawer"; // positioning/scoping lives in the class
    panel.style.display = "none";
    const ahead = el("div");
    ahead.style.cssText =
      "flex:0 0 auto;display:flex;align-items:center;justify-content:space-between;padding:10px 12px;border-bottom:1px solid #e1dfdd;font-weight:600;color:#323130;";
    const atitle = el("span");
    atitle.textContent = say("ribbon.versionHistory");
    const aclose = el("button");
    aclose.textContent = "×";
    aclose.setAttribute("aria-label", say("common.close"));
    aclose.style.cssText = "border:none;background:transparent;font-size:18px;cursor:pointer;color:#605e5c;";
    ahead.append(atitle, aclose);
    const versions = createVersionHistory({
      surfaces,
      backend: backend!,
      docId: () => collabId,
      canWrite: () => access === "write" && !readonly,
      canCompare: () => features.on("compare"),
      canNameOlder: () => pagedHistory,
      signal: teardown.signal,
      changes: changesBetween,
      hasNow: () => ({ suggestions: editor.getReview().suggestions.length > 0, comments: editor.getReview().threads.length > 0 }),
      others: () => {
        const people = new Map(othersHere.map(({ siteId, user }) => [user?.id ?? siteId, user ? personName(user) : say("panels.somebody")]));
        if (runtime.user) people.delete(runtime.user.id); // in another tab
        return [...people.values()];
      },
      onNames: () => history?.redraw(),
      compareWithNow: (old, title) => void showComparison({ doc: old, name: title }, documentNow()).catch(reportCompare),
      restored: (version, takeBack) => {
        if (sync?.getVersion() === version) return editor.restored(takeBack);
        const arrived = ({ seq }: Change): void => {
          if (seq === undefined || seq + 1 < version) return;
          remoteChangeListeners.splice(remoteChangeListeners.indexOf(arrived), 1);
          if (seq + 1 === version) editor.restored(takeBack);
        };
        if ((sync?.getVersion() ?? version) < version) remoteChangeListeners.push(arrived);
      },
      mountPreview: (host, old, review) => {
        const e = createEditor(host, old, { review, engine: newEngine(), paintOptions: { fontRegistry }, surfaces, readonly: true, theme: config.theme, behavior: config.behavior });
        return () => e.destroy();
      },
      loadImages: async (old) => {
        const missing = rehydrateDocMedia(old);
        if (missing.length === 0 || !collabId) return;
        await downloadMedia(backend!, collabId, missing);
        rehydrateDocMedia(old);
      },
      onError: (message) => showNotice(message, "warning"),
    });
    closeVersionPreview = versions.closePreview;
    let open = false;
    /** The list of what people did, once it is there. */
    let history: HistoryList | undefined;
    /** Whether the server can page the history, and name older versions. */
    let pagedHistory = false;
    panel.append(ahead, versions.el);
    shell.workarea.appendChild(panel);

    const newHistory = async (): Promise<HistoryList> => {
      const { createHistoryList } = await import("./ui/historyList");
      return createHistoryList({
        load: async (query) => {
          const answer = (await (await backend!.request(collabId!, `/docs/${encodeURIComponent(collabId!)}/activity${query}`)).json()) as Activity;
          if (!query.startsWith("?entries")) pagedHistory = answer.sittings !== undefined;
          return answer;
        },
        docId: () => (backend ? collabId : null),
        version: () => sync?.getVersion() ?? 0,
        perWord: () => {
          const { words, chars } = countDocument(editor.getDocument());
          return words < 50 ? 6 : chars / words; // what is written here, or English
        },
        named: versions.nameOf,
        open: (version, title, o) => void versions.preview(version, title, o),
        onError: (message) => showNotice(message, "warning"),
      });
    };
    let loadingHistory: Promise<void> | undefined;
    const fetchActivity = async (): Promise<void> => {
      if (!open || !rights.history) return;
      loadingHistory ??= newHistory().then((list) => {
        if (teardown.signal.aborted) return;
        history = list;
        panel.append(list.el);
      }, (e: unknown) => {
        loadingHistory = undefined; // the next time it is asked for
        console.warn("[wordcanvas] failed to load the history:", e);
      });
      await loadingHistory;
      if (open) await history?.refresh();
    };

    // Live refresh: debounced on remote changes (the author's own edits surface
    // via the open-panel poll, since the server doesn't echo them back as remote).
    let refreshTimer: ReturnType<typeof setTimeout> | null = null;
    remoteChangeListeners.push(() => {
      if (refreshTimer) return;
      refreshTimer = setTimeout(() => {
        refreshTimer = null;
        void fetchActivity();
      }, 400);
    });

    let pollTimer: ReturnType<typeof setInterval> | null = null;
    toggleActivity = (): void => {
      if (!open && !rights.history) return;
      open = !open;
      panel.style.display = open ? "flex" : "none";
      if (open) {
        void versions.refresh();
        void fetchActivity();
        pollTimer = setInterval(() => void fetchActivity(), 2500);
      } else if (pollTimer) {
        clearInterval(pollTimer);
        pollTimer = null;
      }
    };
    aclose.addEventListener("click", () => toggleActivity());
    showHistory = (): boolean => {
      if (!open) toggleActivity();
      return open;
    };
    let hideHint: (() => void) | undefined;
    showVersions = (): void => {
      showHistory();
      hideHint?.();
      hideHint = showNotice(say("panels.pickAVersion"), "info");
    };
    panel.addEventListener("click", () => hideHint?.()); // they did, or closed the list
    closeHistory = (): void => {
      if (open) toggleActivity();
      versions.closePreview();
    };
    if (runtime.view?.activity) toggleActivity(); // closed by default; embedder can open it
  }

  // ---- Outline drawer (left navigation pane) ------------------------------
  // Lists every Heading-styled paragraph; clicking one moves the caret there
  // and scrolls it into view. The DOM list is rebuilt only when the set of
  // headings actually changes (so typing doesn't reset the drawer's scroll);
  // the active highlight follows the caret on every change.
  const outlineEl = shell.outline;
  if (outlineEl) {
    // ===== Navigator: a 48px icon rail + swappable tab panels (critique S1) ===
    // One panel unifying the Outline, Bookmarks, page organizer and object lists,
    // in one paradigm: Headings · Pages · Objects · Marks.
    outlineEl.classList.add("cw-navigator");
    const rail = el("div", "cw-nav-rail");
    const content = el("div", "cw-nav-content");
    const head = el("div", "outline-head");
    const title = el("span");
    const closeBtn = el("button");
    closeBtn.innerHTML = "×";
    closeBtn.title = say("panels.closeNavigator");
    closeBtn.setAttribute("aria-label", say("panels.closeNavigator"));
    head.append(title, closeBtn);
    const panels = el("div", "cw-nav-panels");
    content.append(head, panels);
    outlineEl.append(rail, content);
    /** What is typed next goes there, wherever the focus was. */
    const goToBlock = (id: string): void => {
      editor.revealBlock(id);
      editor.focus();
    };

    const mkPanel = (id: string): HTMLElement => {
      const p = el("div", "cw-nav-panel");
      p.dataset["nav"] = id;
      panels.appendChild(p);
      return p;
    };
    const headingsPanel = mkPanel("headings");
    const pagesPanel = mkPanel("pages");
    const objectsPanel = mkPanel("objects");
    const stylesPanel = mkPanel("styles");
    const marksPanel = mkPanel("marks");
    navMarksPanel = marksPanel;
    // Headings tab content: filter + the outline list (rows 9/16).
    const filterWrap = el("div", "cw-outline-filter");
    const filterInput = el("input");
    filterInput.type = "text";
    filterInput.placeholder = say("panels.filterHeadings");
    filterInput.setAttribute("aria-label", say("panels.filterHeadings2"));
    filterWrap.appendChild(filterInput);
    const list = el("div", "cw-outline-list");
    list.setAttribute("role", "tree");
    list.setAttribute("aria-label", say("settings.headings"));
    headingsPanel.append(filterWrap, list);
    // Rail tabs.
    const NAV_LABELS: Record<string, string> = { headings: say("settings.headings"), pages: say("ribbon.groupPages"), objects: say("panels.objects"), styles: say("ribbon.styles"), marks: say("panels.marks") };
    const railBtns = new Map<string, HTMLButtonElement>();
    const setNav = (id: string): void => {
      if (id !== "styles") endStylesPreview(); // leaving the Styles tab drops any live preview
      title.textContent = NAV_LABELS[id] ?? "";
      for (const [k, b] of railBtns) b.classList.toggle("active", k === id);
      for (const p of Array.from(panels.children)) (p as HTMLElement).classList.toggle("active", (p as HTMLElement).dataset["nav"] === id);
      if (id === "objects") buildObjects();
      if (id === "pages") buildPages();
      if (id === "styles") buildStyles();
      if (id === "marks") refreshBookmarks();
    };
    navShow = setNav;
    navAnew = () => {
      stylesPreviewSnap = null; // of the document that is gone
      stylesChild?.destroy();
      stylesChild = null;
      for (const p of [pagesPanel, objectsPanel, stylesPanel]) p.textContent = "";
      setNav([...railBtns].find(([, b]) => b.classList.contains("active"))![0]);
    };
    const railBtn = (id: string, icon: string, label: string): void => {
      const b = el("button", "cw-nav-tab");
      b.innerHTML = icon;
      b.title = label;
      b.setAttribute("aria-label", label);
      b.addEventListener("mousedown", (e) => e.preventDefault());
      b.addEventListener("click", () => setNav(id));
      rail.appendChild(b);
      railBtns.set(id, b);
    };
    railBtn("headings", ICONS.outline, say("settings.headings"));
    railBtn("pages", ICONS.organizePages, say("ribbon.groupPages"));
    railBtn("objects", ICONS.shapes, say("panels.objects"));
    railBtn("styles", ICONS.styleNew, say("ribbon.styles"));
    railBtn("marks", ICONS.bookmark, say("panels.marks"));
    const stylesTab = railBtns.get("styles")!;
    stylesTab.classList.add("cw-changes");
    leaveStyles = (): void => {
      if (stylesTab.classList.contains("active")) setNav("headings");
      railBtns.forEach((b, id) => (b.tabIndex = id === "headings" ? 0 : -1));
    };
    arrowKeys([...railBtns.values()], 1);

    // Objects tab: images / shapes / tables / equations, click to reveal.
    const buildObjects = (): void => {
      objectsPanel.textContent = "";
      const blocks = editor.getDocument().blocks;
      const label = (b: (typeof blocks)[number]): string | null =>
        b.kind === "image" ? say("panels.image") : b.kind === "shape" ? say("ribbon.groupShape") : b.kind === "table" ? say("ribbon.table") : b.kind === "equation" ? say("ribbon.equation") : null;
      let n = 0;
      const counts: Record<string, number> = {};
      for (const b of blocks) {
        const l = label(b);
        if (!l) continue;
        counts[l] = (counts[l] ?? 0) + 1;
        const row = el("button", "outline-item");
        const lbl = el("span", "outline-label");
        lbl.textContent = `${l} ${counts[l]}`;
        row.appendChild(lbl);
        row.addEventListener("mousedown", (e) => e.preventDefault());
        row.addEventListener("click", () => goToBlock(b.id));
        objectsPanel.appendChild(row);
        n++;
      }
      if (n === 0) {
        const empty = el("div", "outline-empty");
        empty.textContent = say("panels.noObjectsYet");
        objectsPanel.appendChild(empty);
      }
    };

    // Pages tab: a page list (jump to a page) + the reorder overlay.
    const buildPages = (): void => {
      pagesPanel.textContent = "";
      if (config.organizePages) {
        const act = el("button", "cw-nav-action cw-changes");
        act.textContent = say("panels.reorderPages");
        act.addEventListener("mousedown", (e) => e.preventDefault());
        act.addEventListener("click", () => openOrganize());
        pagesPanel.appendChild(act);
      }
      const blocks = editor.getDocument().blocks;
      const firstBlockOnPage = new Map<number, string>();
      for (const b of blocks) {
        const p = editor.getBlockPage(b.id);
        if (p != null && !firstBlockOnPage.has(p)) firstBlockOnPage.set(p, b.id);
      }
      // Take the count from the layout, not from the blocks: getBlockPage is null for
      // any block the layout hasn't placed (in the sample doc, 52 of 184), and a page
      // can legitimately hold no top-level block at all — the sample's last page is
      // exactly that, so deriving the count from blocks drops it from the list.
      const lastPage = Math.max(1, editor.getLayoutInfo().pageCount);
      for (let p = 1; p <= lastPage; p++) {
        const row = el("button", "outline-item");
        const lbl = el("span", "outline-label");
        lbl.textContent = say("panels.pageN", { n: p });
        row.appendChild(lbl);
        const target = firstBlockOnPage.get(p);
        row.addEventListener("mousedown", (e) => e.preventDefault());
        if (target) row.addEventListener("click", () => goToBlock(target));
        pagesPanel.appendChild(row);
      }
    };
    // Styles tab (S2): a live styles panel — hover to preview, click to apply,
    // right-click for select-all-instances / update-to-match / rename-everywhere.
    // A chip surfaces the caret's direct-formatting overrides. Preview uses the
    // "transient" apply + restoreParagraphsCmd primitives (no undo pollution).
    let stylesChild: ReturnType<typeof editor.createChild> | null = null;
    let stylesPreviewSnap: ParaSnapshot[] | null = null;
    const endStylesPreview = (): void => {
      if (stylesPreviewSnap) { editor.dispatch(restoreParagraphsCmd(stylesPreviewSnap)); stylesPreviewSnap = null; }
    };
    const buildStyles = (): void => {
      endStylesPreview();
      stylesPanel.textContent = "";
      stylesChild?.destroy();
      stylesChild = editor.createChild();
      const child = stylesChild;
      const doc = editor.getDocument();
      const sheet = doc.stylesheet ?? defaultStylesheet();
      const caret = editor.getSelection()?.focus ?? null;

      if (caret && hasDirectFormattingAt(doc, caret)) {
        const chip = el("div", "cw-styles-chip");
        const txt = el("span");
        txt.textContent = say("panels.directFormatting");
        const clearBtn = el("button", "cw-styles-chip-clear");
        clearBtn.textContent = say("panels.clear");
        clearBtn.title = say("panels.resetThisTextToItsParagraph");
        clearBtn.addEventListener("mousedown", (e) => e.preventDefault());
        clearBtn.addEventListener("click", () => {
          const s = editor.getSelection();
          if (!s) return;
          const collapsed = s.anchor.blockId === s.focus.blockId && s.anchor.offset === s.focus.offset;
          const orig = s.focus;
          // clearCharFormatting no-ops on a collapsed caret — expand to the whole
          // paragraph so "Clear" always does something, then re-bake its named style
          // (clear resets to raw defaults; the style re-application restores it).
          if (collapsed) {
            const b = editor.getDocument().blocks.find((x) => x.id === s.focus.blockId);
            const len = b && b.kind === "paragraph" ? b.runs.reduce((nn, r) => nn + r.text.length, 0) : 0;
            editor.setSelection({ anchor: { blockId: s.focus.blockId, offset: 0 }, focus: { blockId: s.focus.blockId, offset: len } });
          }
          editor.dispatch(clearCharFormatting());
          const sid = editor.currentFormat().styleId;
          if (sid) editor.dispatch(applyNamedStyle(sid));
          editor.setSelection({ anchor: orig, focus: orig });
          editor.focus();
          buildStyles();
        });
        chip.append(txt, clearBtn);
        stylesPanel.appendChild(chip);
      }

      const listEl = el("div", "cw-styles-list");
      stylesPanel.appendChild(listEl);
      const currentId = editor.currentFormat().styleId;

      // Paragraphs the apply would touch — snapshotted before a transient preview.
      const affectedParas = (): ParaSnapshot[] => {
        const s = editor.getSelection();
        if (!s) return [];
        const blocks = editor.getDocument().blocks;
        const ai = blocks.findIndex((b) => b.id === s.anchor.blockId);
        const fi = blocks.findIndex((b) => b.id === s.focus.blockId);
        if (ai < 0 || fi < 0) return []; // not top-level (e.g. a table cell) — skip preview
        const [lo, hi] = ai <= fi ? [ai, fi] : [fi, ai];
        const out: ParaSnapshot[] = [];
        for (const b of blocks.slice(lo, hi + 1)) if (b.kind === "paragraph") out.push({ id: b.id, style: b.style, runs: b.runs });
        return out;
      };

      const selectAllInstances = (styleId: string): void => {
        const ranges = styleInstanceRanges(editor.getDocument(), styleId);
        if (!ranges.length) return;
        const first = ranges[0]!;
        editor.setSelection({ anchor: { blockId: first.blockId, offset: first.start }, focus: { blockId: first.blockId, offset: first.end } });
        editor.revealBlock(first.blockId);
        editor.setDecorations(ranges.map((r) => ({
          type: "highlight" as const, color: "#1a73e8", opacity: 0.26,
          range: { anchor: { blockId: r.blockId, offset: r.start }, focus: { blockId: r.blockId, offset: r.end } },
        })));
        // Guarded: unmounting inside the 4s window would otherwise call into a
        // destroyed editor.
        window.setTimeout(() => {
          if (!teardown.signal.aborted) editor.setDecorations([]);
        }, 4000); // flash all instances, don't linger
        editor.focus();
      };

      const renameStyle = (styleId: string, currentName: string): void => {
        showInputDialog({
          surfaces,
          title: say("panels.renameStyle"), label: say("panels.styleName"), initial: currentName, okLabel: say("panels.rename"),
          validate: (v) => (v.trim() === "" ? say("panels.enterAName") : null),
          onSubmit: (next) => { if (next.trim() !== currentName) editor.dispatch(renameNamedStyle(styleId, next.trim())); editor.focus(); buildStyles(); },
        });
      };

      for (const st of sheet.styles) {
        const isChar = styleType(st) === "character";
        const count = styleInstanceRanges(doc, st.id).length;
        const card = el("button", "cw-style-card");
        if (st.id === currentId) card.classList.add("current");
        const swatch = el("span", "cw-style-swatch");
        const name = el("span", "cw-style-name");
        name.textContent = styleTitle(st.name) + (isChar ? " ⓐ" : "");
        const cnt = el("span", "cw-style-count");
        cnt.textContent = count > 0 ? String(count) : "";
        card.append(swatch, name, cnt);
        card.title = count ? say("panels.applyStyleUsed", { name: styleTitle(st.name), n: count }) : say("panels.applyStyle", { name: styleTitle(st.name) });
        child.render(swatch, { kind: "styleSample", styleId: st.id, sampleText: "AaBbCc" }, { fit: true, widthPx: 88, maxHeightPx: 24 });
        card.addEventListener("mousedown", (e) => e.preventDefault());
        card.addEventListener("mouseenter", () => {
          endStylesPreview();
          const snap = affectedParas();
          if (!snap.length) return;
          stylesPreviewSnap = snap;
          editor.dispatch(isChar ? applyCharStyle(st.id, "transient") : applyNamedStyle(st.id, "transient"));
        });
        card.addEventListener("mouseleave", endStylesPreview);
        card.addEventListener("click", () => {
          endStylesPreview();
          editor.dispatch(isChar ? applyCharStyle(st.id) : applyNamedStyle(st.id));
          editor.focus();
          buildStyles();
        });
        card.addEventListener("contextmenu", (e) => {
          e.preventDefault();
          endStylesPreview();
          const entries: MenuEntry[] = [
            { kind: "item", label: say("panels.selectAllInstances"), disabled: count === 0, onClick: () => selectAllInstances(st.id) },
            { kind: "item", label: say("panels.updateToMatchSelection"), onClick: () => { editor.dispatch(updateStyleToSelection(st.id)); editor.focus(); buildStyles(); } },
            { kind: "item", label: say("panels.renameEverywhere"), onClick: () => renameStyle(st.id, st.name) },
          ];
          showContextMenu(e.clientX, e.clientY, entries, { onClose: surfaces.focusText });
        });
        listEl.appendChild(card);
      }
      if (sheet.styles.length === 0) {
        const empty = el("div", "outline-empty");
        empty.textContent = say("panels.noStylesDefined");
        stylesPanel.appendChild(empty);
      }
    };
    setNav("headings"); // default tab
    // Drag-to-resize handle on the pane's right edge (O5).
    const resizer = el("div", "cw-outline-resize");
    resizer.title = say("panels.dragToResize");
    outlineEl.appendChild(resizer);
    resizer.addEventListener("mousedown", (e) => {
      e.preventDefault();
      const startX = e.clientX;
      const startW = outlineEl.getBoundingClientRect().width;
      const onMove = (ev: MouseEvent): void => {
        const w = Math.max(180, Math.min(520, startW + (ev.clientX - startX)));
        outlineEl.style.flex = `0 0 ${w}px`;
        outlineEl.style.width = `${w}px`;
      };
      const onUp = (): void => {
        document.removeEventListener("mousemove", onMove);
        document.removeEventListener("mouseup", onUp);
      };
      document.addEventListener("mousemove", onMove);
      document.addEventListener("mouseup", onUp);
    });

    const collapsed = new Set<string>(); // heading ids whose sub-tree is collapsed
    let filterText = "";

    // Detect a heading + its outline level. Real .docx files name their styles
    // "Heading 1" but keep an OPAQUE styleId (e.g. "Style27"), so we resolve the
    // level through the stylesheet's name/basedOn chain — mirroring the
    // importer's isHeading(). Built-in ids like "Heading1"/"Title" still match
    // directly (the sample document has no separate stylesheet entry for them).
    const labelLevel = (label: string | undefined): number | null => {
      if (!label) return null;
      const m = /^\s*heading\s*([1-9])/i.exec(label);
      if (m) return Number(m[1]);
      if (/^\s*title\s*$/i.test(label)) return 0;
      if (/^\s*heading\s*$/i.test(label)) return 1; // "Heading" with no number, but not "Table heading"
      return null;
    };
    const headingLevel = (styleId: string | undefined): number | null => {
      if (!styleId) return null;
      const sheet = editor.getDocument().stylesheet ?? defaultStylesheet();
      let level = labelLevel(styleId);
      const seen = new Set<string>();
      for (
        let cur = styleById(sheet, styleId);
        cur && level === null && !seen.has(cur.id);
        cur = cur.basedOn ? styleById(sheet, cur.basedOn) : undefined
      ) {
        seen.add(cur.id);
        level = labelLevel(cur.name) ?? labelLevel(cur.id);
      }
      return level;
    };
    type Entry = { id: string; index: number; level: number; text: string };
    let entries: Entry[] = [];
    const rows = new Map<string, HTMLElement>();
    const pageSpans = new Map<string, HTMLElement>();
    let lastSig = "\0"; // sentinel — guarantees the first render runs

    const updateActive = (): void => {
      const caret = editor.getSelection()?.focus.blockId ?? null;
      const ci = caret ? editor.getDocument().blocks.findIndex((b) => b.id === caret) : -1;
      let activeId: string | null = null;
      for (const e of entries) if (ci >= 0 && e.index <= ci) activeId = e.id; // nearest heading at/above caret
      for (const [id, r] of rows) r.classList.toggle("active", id === activeId);
    };
    const updatePages = (): void => {
      for (const [id, span] of pageSpans) {
        const page = String(editor.getBlockPage(id) ?? "");
        // Writing the same again costs a layout of the whole list, on every key.
        if (span.textContent !== page) span.textContent = page;
      }
    };
    const hasChildren = (i: number): boolean => i + 1 < entries.length && entries[i + 1]!.level > entries[i]!.level;

    // Drag-to-reorder (O1): dragging a heading moves its WHOLE section — the
    // heading plus every block up to the next same-or-shallower heading —
    // reusing the block-range move that Organize Pages uses (never splits).
    let dragFromId: string | null = null;
    const dropLine = el("div", "cw-outline-drop");
    dropLine.style.display = "none";
    outlineEl.appendChild(dropLine);
    const sectionRange = (headingId: string): { firstId: string; lastId: string } | null => {
      const blocks = editor.getDocument().blocks;
      const i = entries.findIndex((e) => e.id === headingId);
      const startIdx = blocks.findIndex((b) => b.id === headingId);
      if (i < 0 || startIdx < 0) return null;
      let endIdx = blocks.length;
      for (let j = i + 1; j < entries.length; j++) {
        if (entries[j]!.level <= entries[i]!.level) {
          // `entries` is cached from dragstart; an edit landing mid-drag can leave a
          // heading id the document no longer has. findIndex would return -1 and walk
          // us off the front of the array — keep the to-end-of-document default instead.
          const at = blocks.findIndex((b) => b.id === entries[j]!.id);
          if (at > startIdx) endIdx = at;
          break;
        }
      }
      const lastBlock = blocks[endIdx - 1];
      if (!lastBlock) return null;
      return { firstId: blocks[startIdx]!.id, lastId: lastBlock.id };
    };
    const afterAnchor = (headingId: string): string | null => {
      const i = entries.findIndex((e) => e.id === headingId);
      for (let j = i + 1; j < entries.length; j++) if (entries[j]!.level <= entries[i]!.level) return entries[j]!.id;
      return null;
    };
    const performDrop = (targetId: string, after: boolean): void => {
      if (!dragFromId || dragFromId === targetId) return;
      const range = sectionRange(dragFromId);
      if (!range) return;
      const anchorId = after ? afterAnchor(targetId) : targetId;
      editor.dispatch(reorderPageGroupCmd(range.firstId, range.lastId, anchorId));
      editor.focus();
    };

    // Render the visible rows (O2 collapse + O3 filter + O4 level styling + O6
    // page numbers). Structure-only; page numbers/active state patch separately.
    const render = (): void => {
      list.textContent = "";
      rows.clear();
      pageSpans.clear();
      if (entries.length === 0) {
        const empty = el("div", "outline-empty");
        empty.textContent = say("panels.noHeadingsYet");
        list.appendChild(empty);
        return;
      }
      const q = filterText.trim().toLowerCase();
      let collapseLevel: number | null = null; // while set, hide entries deeper than it
      entries.forEach((e, i) => {
        let visible: boolean;
        if (q) visible = e.text.toLowerCase().includes(q); // filter is flat, ignores collapse
        else if (collapseLevel !== null && e.level > collapseLevel) visible = false;
        else {
          collapseLevel = null;
          visible = true;
          if (collapsed.has(e.id) && hasChildren(i)) collapseLevel = e.level;
        }
        if (!visible) return;
        const row = el("div", `outline-item lvl-${Math.min(e.level, 3)}`);
        row.style.paddingLeft = `${6 + e.level * 12}px`;
        const chev = el("button", "outline-chevron");
        chev.setAttribute("aria-hidden", "true");
        chev.tabIndex = -1; // the arrow keys on the label do the same
        if (hasChildren(i) && !q) {
          const isCol = collapsed.has(e.id);
          chev.textContent = isCol ? "▸" : "▾";
          chev.title = isCol ? say("panels.expandSection") : say("panels.collapseSection");
          chev.addEventListener("mousedown", (ev) => ev.preventDefault());
          chev.addEventListener("click", (ev) => {
            ev.stopPropagation();
            if (collapsed.has(e.id)) collapsed.delete(e.id);
            else collapsed.add(e.id);
            build();
          });
        } else {
          chev.classList.add("leaf");
        }
        const label = el("span", "outline-label");
        label.textContent = e.text;
        label.title = e.text; // full text on hover — truncation is never unrecoverable (O5)
        label.setAttribute("role", "treeitem");
        label.setAttribute("aria-level", String(e.level + 1));
        if (hasChildren(i) && !q) label.setAttribute("aria-expanded", String(!collapsed.has(e.id)));
        label.addEventListener("keydown", (ev) => {
          if (label.getAttribute("aria-expanded") !== (ev.key === "ArrowRight" ? "false" : ev.key === "ArrowLeft" ? "true" : "")) return;
          ev.preventDefault();
          ev.stopImmediatePropagation(); // not on to the next heading
          chev.click();
          rows.get(e.id)?.querySelector<HTMLElement>(".outline-label")?.focus();
        });
        const page = el("span", "outline-page");
        row.append(chev, label, page);
        row.addEventListener("mousedown", (ev) => ev.preventDefault());
        row.addEventListener("click", () => goToBlock(e.id));
        // Drag-to-reorder this heading's section.
        row.draggable = true;
        row.addEventListener("dragstart", (ev) => {
          if (editor.getMode() === "view") return ev.preventDefault();
          dragFromId = e.id;
          if (ev.dataTransfer) { ev.dataTransfer.setData("text/plain", e.id); ev.dataTransfer.effectAllowed = "move"; }
          row.classList.add("cw-outline-dragging");
        });
        row.addEventListener("dragend", () => { row.classList.remove("cw-outline-dragging"); dropLine.style.display = "none"; dragFromId = null; });
        row.addEventListener("dragover", (ev) => {
          if (!dragFromId || dragFromId === e.id) return;
          ev.preventDefault();
          if (ev.dataTransfer) ev.dataTransfer.dropEffect = "move";
          const r = row.getBoundingClientRect();
          const after = ev.clientY > r.top + r.height / 2;
          row.dataset["dropAfter"] = after ? "1" : "0";
          dropLine.style.display = "block";
          dropLine.style.top = `${(after ? r.bottom : r.top) - outlineEl.getBoundingClientRect().top}px`;
        });
        row.addEventListener("drop", (ev) => {
          ev.preventDefault();
          performDrop(e.id, row.dataset["dropAfter"] === "1");
          dropLine.style.display = "none";
        });
        rows.set(e.id, row);
        pageSpans.set(e.id, page);
        list.appendChild(row);
      });
      arrowKeys([...list.querySelectorAll<HTMLElement>(".outline-label")], 1);
    };

    const build = (): void => {
      const collected: Entry[] = [];
      const live = editor.getDocument();
      const review = editor.getReview();
      const at = new Map(review.suggestions.length > 0 ? live.blocks.map((b, i) => [b.id, i]) : []);
      // Only what is to go from headings: the rest is in the text already, and to settle all of
      // them at every key would be felt.
      const suggestions = review.suggestions.filter(({ kind, anchor: { start, end } }) => {
        const [from, to] = [at.get(start.blockId), at.get(end.blockId)];
        return kind === "delete" && from !== undefined && to !== undefined &&
          live.blocks.slice(from, to + 1).some((b) => b.kind === "paragraph" && headingLevel(b.style.namedStyle) !== null);
      });
      const agreed = bakeReview(live, { ...review, suggestions }, "accept"); // as the contents have them
      const numbers = listMarkers(agreed);
      agreed.blocks.forEach((b, i) => {
        const index = at.size > 0 ? at.get(b.id) : i;
        if (b.kind !== "paragraph" || index === undefined) return;
        const level = headingLevel(b.style.namedStyle);
        if (level === null) return;
        const text = b.runs.map((r) => r.text).join("").replace(/\v/g, " ").trim();
        if (text === "") return; // skip empty heading-styled paragraphs (structural artifacts)
        const number = numbers.get(b.id);
        collected.push({ id: b.id, index, level, text: number ? `${number} ${text}` : text });
      });
      entries = collected;
      // Re-render only when the heading set / collapse / filter changed, so
      // typing (which fires refreshOutline) doesn't reset the pane's scroll.
      const sig =
        collected.map((c) => `${c.id}|${c.level}|${c.text}`).join("\n") +
        "\u0001" + [...collapsed].sort().join(",") +
        "\u0001" + filterText.trim().toLowerCase();
      if (sig !== lastSig) {
        lastSig = sig;
        render();
      }
      updatePages();
      updateActive();
    };

    filterInput.addEventListener("input", () => {
      filterText = filterInput.value;
      build();
    });

    let open = false;
    const setOpen = (v: boolean): void => {
      open = v;
      outlineEl.classList.toggle("open", v);
      outlineBtn.classList.toggle("active", v);
      if (v) build();
    };
    closeBtn.addEventListener("click", () => { setOpen(false); autoCollapsedOutline = false; }); // manual close cancels auto-reopen
    outlineToggle = (): void => { setOpen(!open); autoCollapsedOutline = false; };
    refreshOutline = (): void => {
      if (open) build();
    };
    setOutlineOpen = setOpen; // for the responsive auto-collapse (row 12)
    isOutlineOpen = (): boolean => open;
    setOpen(runtime.view?.outline ?? true); // visible by default; embedder can start it closed
  }

  // ---- Bookmarks panel (list + Go To + add/rename/delete) -----------------
  {
    // Bookmarks render into the Navigator's Marks tab (row 17), not a drawer.
    const addBtn = el("button", "cw-nav-action cw-changes");
    addBtn.textContent = say("panels.addBookmark");
    addBtn.title = say("panels.addABookmarkForTheCurrent");
    const list = el("div", "cw-outline-list");
    if (navMarksPanel) navMarksPanel.append(addBtn, list);

    // OOXML bookmark-name rules — a native prompt() could neither enforce nor
    // explain these (critique B5). Returns an error message, or null when valid.
    const bookmarkNameError = (raw: string, self?: string): string | null => {
      const n = raw.trim();
      if (n === "") return say("panels.enterAName");
      if (n.length > 40) return say("panels.nameTooLong");
      if (/\s/.test(n)) return say("panels.nameHasSpaces");
      if (!/^[A-Za-z_][A-Za-z0-9_]*$/.test(n)) return say("panels.nameStartsWrong");
      if (n !== self && Object.prototype.hasOwnProperty.call(editor.getDocument().bookmarks ?? {}, n)) return say("panels.alreadyExists", { name: n });
      return null;
    };

    const build = (): void => {
      const names = Object.keys(editor.getDocument().bookmarks ?? {}).filter((n) => !isHiddenBookmark(n)).sort((a, b) => a.localeCompare(b));
      list.textContent = "";
      if (names.length === 0) {
        const empty = el("div", "outline-empty");
        empty.textContent = editor.getMode() === "view" ? say("panels.noBookmarks") : say("panels.noBookmarksAdd");
        list.appendChild(empty);
        return;
      }
      for (const name of names) {
        const row = el("div");
        row.style.cssText = "display:flex;align-items:center;gap:2px;padding:0 6px 0 0;";
        const go = el("button", "outline-item");
        go.style.cssText = "flex:1 1 auto;";
        go.textContent = name;
        go.title = say("panels.goTo", { name });
        go.addEventListener("mousedown", (e) => e.preventDefault());
        go.addEventListener("click", () => {
          editor.revealBookmark(name);
          editor.focus();
        });
        const iconBtn = (glyph: string, tip: string, onClick: () => void): HTMLButtonElement => {
          const b = el("button", "cw-changes");
          b.textContent = glyph;
          b.title = tip;
          b.style.cssText = "border:none;background:transparent;cursor:pointer;color:#605e5c;width:24px;height:24px;border-radius:4px;font-size:13px;";
          b.addEventListener("mousedown", (e) => e.preventDefault());
          b.addEventListener("click", onClick);
          return b;
        };
        const renameB = iconBtn("✎", say("panels.renameBookmark"), () => {
          showInputDialog({
            surfaces,
            title: say("panels.renameBookmark"),
            label: say("panels.bookmarkName"),
            initial: name,
            okLabel: say("panels.rename"),
            validate: (v) => bookmarkNameError(v, name),
            onSubmit: (next) => {
              if (next.trim() !== name) editor.dispatch(renameBookmarkCmd(name, next.trim()));
              editor.focus();
            },
          });
        });
        const delB = iconBtn("🗑", say("panels.deleteBookmark"), () => {
          editor.dispatch(removeBookmarkCmd(name));
          editor.focus();
        });
        row.append(go, renameB, delB);
        list.appendChild(row);
      }
    };

    addBtn.addEventListener("click", () => {
      showInputDialog({
        surfaces,
        title: say("panels.addBookmark2"),
        label: say("panels.bookmarkName"),
        placeholder: say("panels.eGIntroduction"),
        okLabel: say("common.add"),
        validate: (v) => bookmarkNameError(v),
        onSubmit: (name) => {
          editor.dispatch(addBookmarkCmd(name.trim()));
          editor.focus();
          build();
        },
      });
    });
    toggleBookmarks = (): void => { setOutlineOpen(true); navShow("marks"); };
    refreshBookmarks = (): void => { if (navMarksPanel) build(); };
    build();
    if (runtime.view?.bookmarks) { setOutlineOpen(true); navShow("marks"); }
  }

  // ---- Review pane (track changes + comments) — docked right, in-shell ----
  const COMMENT_STYLE = { ...DEFAULT_CHAR_STYLE };
  const commentFragment = (text: string): Fragment => [{ text, style: COMMENT_STYLE }];
  {
    const reviewEl = shell.review;
    const authorName = personName;
    /** Anybody can write any name into a file, so nobody should take it for that of somebody who signed in. */
    const fromFile = (a: { id: string }): HTMLElement[] => {
      if (!isFileAuthor(a)) return [];
      const mark = el("span", "cw-from-file");
      mark.textContent = say("panels.fromTheFile");
      mark.title = say("panels.fromTheFileTip");
      mark.setAttribute("role", "img"); // or a screen reader says only what is in it
      mark.setAttribute("aria-label", say("panels.fromTheFileLabel", { tip: mark.title }));
      return [mark];
    };
    const timeAgo = (ms: number): string => {
      const s = Math.max(0, Math.round((Date.now() - ms) / 1000));
      if (s < 60) return say("panels.justNow");
      const m = Math.round(s / 60);
      if (m < 60) return say("panels.mAgo", { m });
      const h = Math.round(m / 60);
      if (h < 24) return say("panels.hAgo", { h });
      return say("panels.dAgo", { d: Math.round(h / 24) });
    };
    const mkBtn = (cls: string, label: string, onClick: () => void): HTMLButtonElement => {
      const b = el("button") as HTMLButtonElement;
      b.className = cls;
      b.textContent = label;
      b.addEventListener("mousedown", (e) => e.preventDefault());
      b.addEventListener("click", onClick);
      return b;
    };

    // header
    const head = el("div", "cw-review-head");
    const title = el("span", "cw-review-title");
    title.textContent = say("ribbon.tabReview");
    const closeBtn = mkBtn("cw-review-close", "×", () => setOpen(false));
    closeBtn.title = say("common.close");
    closeBtn.setAttribute("aria-label", say("common.close"));
    head.append(title, closeBtn);

    // tabs
    const tabs = el("div", "cw-review-tabs");
    const tabSug = el("button", "cw-review-tab") as HTMLButtonElement;
    const tabCom = el("button", "cw-review-tab cw-review-tab-comments") as HTMLButtonElement;
    const sugPill = el("span", "cw-pill");
    const comPill = el("span", "cw-pill");
    tabSug.append(document.createTextNode(`${say("ribbon.suggestions")} `), sugPill);
    tabCom.append(document.createTextNode(`${say("ribbon.comments")} `), comPill);
    tabs.append(tabSug, tabCom);

    const body = el("div", "cw-review-body");
    reviewEl.append(head, tabs, body);

    let activeTab: "suggestions" | "comments" = access === "comment" && rights.comments ? "comments" : "suggestions";
    /** Replies that aren't sent yet, by thread: the pane is drawn anew at every change. */
    const replies = new Map<string, ReplyDraft>();
    const dropReply = (threadId: string): void => {
      replies.get(threadId)?.onSettled?.();
      replies.delete(threadId);
    };

    const emptyState = (ico: string, text: string): HTMLElement => {
      const e = el("div", "cw-review-empty");
      const i = el("div", "cw-review-empty-ico");
      i.textContent = ico;
      const t = el("div");
      t.textContent = text;
      e.append(i, t);
      return e;
    };

    const renderSuggestions = (review: ReturnType<typeof editor.getReview>): void => {
      const shown = suggestionCards(editor.getDocument(), review, inShared);
      if (shown.length === 0) {
        if (!reviewMissing) body.append(emptyState("✦", (accessOpts().allowedModes ?? runtime.allowedModes)?.includes("suggest") ?? true
          ? say("panels.noSuggestionsYet")
          : say("panels.noSuggestionsToSee")));
        return;
      }
      // Nobody settles them who can't change the text.
      const maySettle = editor.getMode() !== "view";
      const bar = el("div", "cw-review-actions");
      if (maySettle) bar.append(
        mkBtn("cw-btn cw-btn-accept cw-btn-sm", say("panels.acceptAll"), () => { editor.acceptAllSuggestions(); editor.focus(); }),
        mkBtn("cw-btn cw-btn-reject cw-btn-sm", say("panels.rejectAll"), () => { editor.rejectAllSuggestions(); editor.focus(); }),
      );
      if (maySettle) body.append(bar);
      for (const { suggestion: s, title: name, deleted, inserted } of shown) {
        const card = el("div", "cw-sug");
        card.style.setProperty("--cw-author", colorForId(s.author.id));
        const top = el("div", "cw-sug-top");
        const kind = el("div", "cw-sug-kind");
        const dot = el("span", "cw-dot");
        kind.append(dot, document.createTextNode(name));
        const meta = el("div", "cw-sug-meta");
        meta.append(authorName(s.author), ...fromFile(s.author), ` · ${timeAgo(s.createdAt)}`);
        top.append(kind, meta);
        const actions = el("div", "cw-sug-actions");
        const settle = [
          mkBtn("cw-btn cw-btn-accept cw-btn-sm", say("panels.acceptMark"), () => { editor.acceptSuggestion(s.id); editor.focus(); }),
          mkBtn("cw-btn cw-btn-reject cw-btn-sm", say("panels.rejectMark"), () => { editor.rejectSuggestion(s.id); editor.focus(); }),
        ];
        const what = [name, (deleted || inserted || "").replace(/\s+/g, " ").trim().slice(0, 80)].filter(Boolean).join(", ");
        settle.forEach((b, i) => b.setAttribute("aria-label", `${i === 0 ? say("panels.accept") : say("panels.reject")}: ${what}`));
        if (maySettle) actions.append(...settle);
        card.append(top);
        for (const [tag, words] of [["del", deleted], ["ins", inserted]] as const) if (words) {
          const text = el(tag, "cw-sug-text");
          text.textContent = words.length > 2000 ? `${words.slice(0, 2000)}…` : words;
          card.append(text);
        }
        card.append(actions);
        card.addEventListener("click", (e) => {
          if (!(e.target as HTMLElement).closest("button")) editor.revealReview(s.id);
        });
        body.append(card);
      }
    };

    // Render a comment body as text + highlighted @mention chips (matched against
    // the comment's resolved mentions; longest display first to avoid overlaps).
    const renderCommentBody = (host: HTMLElement, text: string, mentions?: { firstName: string; lastName: string }[]): void => {
      const tokens = (mentions ?? []).map((u) => `@${userDisplayName(u)}`).sort((a, b) => b.length - a.length);
      if (tokens.length === 0) {
        host.textContent = text;
        return;
      }
      let rest = text;
      while (rest.length > 0) {
        let at = -1;
        let tok = "";
        for (const n of tokens) {
          const i = rest.indexOf(n);
          if (i >= 0 && (at < 0 || i < at)) { at = i; tok = n; }
        }
        if (at < 0) { host.appendChild(document.createTextNode(rest)); break; }
        if (at > 0) host.appendChild(document.createTextNode(rest.slice(0, at)));
        const chip = el("span", "cw-mention");
        chip.textContent = tok;
        host.appendChild(chip);
        rest = rest.slice(at + tok.length);
      }
    };

    const renderComments = (review: ReturnType<typeof editor.getReview>): void => {
      if (review.threads.length === 0) {
        if (!reviewMissing) body.append(emptyState("💬", mayComment()
          ? say("panels.noCommentsHowTo")
          : say("panels.noCommentsYet")));
        return;
      }
      for (const t of review.threads) {
        const card = el("div", t.status === "resolved" ? "cw-thread resolved" : "cw-thread");
        card.dataset["thread"] = t.id;
        for (const c of t.comments) {
          const cm = el("div", "cw-comment");
          const main = el("div", "cw-comment-main");
          const who = el("div", "cw-comment-who");
          who.textContent = authorName(c.author);
          const when = el("span", "cw-comment-when");
          when.textContent = timeAgo(c.createdAt);
          who.append(...fromFile(c.author), when);
          const text = el("div", "cw-comment-body");
          renderCommentBody(text, c.body.map((r) => r.text).join(""), c.mentions);
          main.append(who, text);
          cm.append(avatarOf(c.author, "cw-avatar", 28, runtime.avatar), main);
          card.append(cm);
        }
        // inline reply editor (Google-Docs-style, no prompt)
        const replyBox = el("div", "cw-reply-box");
        const replyTa = el("textarea") as HTMLTextAreaElement;
        replyTa.placeholder = say("panels.replyHere");
        replyTa.style.cssText = "flex:1 1 auto;resize:none;min-height:34px;border:1px solid #dadce0;border-radius:6px;padding:6px 8px;font:13px/1.4 inherit;outline:none;";
        const draft = replies.get(t.id);
        replyTa.dataset["thread"] = t.id;
        replyTa.value = draft?.text ?? "";
        replyBox.classList.toggle("open", draft !== undefined);
        const replyMentions = attachMentionAutocomplete(replyTa, () => editor.getKnownUsers(), draft?.mentions, runtime.avatar);
        replyTa.addEventListener("input", () => {
          if (replyTa.value.trim()) replies.set(t.id, { text: replyTa.value, mentions: replyMentions.getMentions(), why: draft?.why, onSettled: draft?.onSettled });
          else dropReply(t.id);
        });
        replyTa.addEventListener("keydown", (e) => {
          if (e.defaultPrevented) return; // for the list of names
          if (e.key === "Escape") editor.focus();
          else if (e.key === "Enter" && (e.ctrlKey || e.metaKey)) {
            e.preventDefault(); // the document has the focus by then, and would take it as a page break
            replySend.click();
          }
        });
        const replySend = mkBtn("cw-btn cw-btn-primary cw-btn-sm", say("panels.reply"), () => {
          const v = replyTa.value.trim();
          if (!v) return;
          replies.delete(t.id);
          editor.replyToComment(t.id, commentFragment(v), replyMentions.getMentions());
          draft?.onSettled?.();
          editor.focus();
        });
        replyBox.append(replyTa, replySend);
        if (draft?.why) {
          const why = el("div", "cw-draft-why");
          why.setAttribute("role", "alert");
          why.textContent = draft.why;
          card.append(why);
        }
        const actions = el("div", "cw-thread-actions");
        if (t.status === "resolved") {
          const tag = el("span", "cw-resolved-tag");
          tag.textContent = say("panels.resolved");
          actions.append(tag);
          if (mayComment()) actions.append(mkBtn("cw-btn cw-btn-ghost cw-btn-sm", say("panels.reopen"), () => { editor.resolveThread(t.id, false); editor.focus(); }));
        } else if (mayComment()) {
          actions.append(
            mkBtn("cw-btn cw-btn-ghost cw-btn-sm", say("panels.reply"), () => replyTo(t.id)),
            mkBtn("cw-btn cw-btn-ghost cw-btn-sm", say("panels.resolve"), () => { editor.resolveThread(t.id, true); editor.focus(); }),
          );
        }
        if (mayComment()) card.append(replyBox);
        if (actions.childElementCount > 0) card.append(actions);
        card.addEventListener("click", (e) => {
          if (!(e.target as HTMLElement).closest("button, textarea, .cw-reply-box")) editor.revealReview(t.id);
        });
        body.append(card);
      }
    };

    /** The thread that the host asked to show, until somebody clicks another or closes the pane. */
    let shown: string | null = null;
    const markShown = (): void => {
      for (const card of body.querySelectorAll<HTMLElement>(".cw-thread")) card.classList.toggle("shown", card.dataset["thread"] === shown);
    };
    const build = (): void => {
      const review = editor.getReview();
      if (!rights.comments) activeTab = "suggestions";
      sugPill.textContent = reviewMissing ? "?" : String(shownSuggestions(editor.getDocument(), review).length);
      comPill.textContent = reviewMissing ? "?" : String(review.threads.filter((t) => t.status === "open").length);
      tabSug.classList.toggle("active", activeTab === "suggestions");
      tabCom.classList.toggle("active", activeTab === "comments");
      const typing = body.querySelector<HTMLTextAreaElement>("textarea:focus");
      const caret = typing && ([typing.selectionStart, typing.selectionEnd] as const);
      const scroller = getComputedStyle(body).overflowY === "visible" ? shell.review : body; // all of it scrolls on a phone that is held sideways
      const { scrollTop } = scroller;
      body.textContent = "";
      if (reviewMissing) {
        const missing = el("div", "cw-review-missing");
        missing.setAttribute("role", "status");
        missing.textContent = rights.comments ? say("panels.missingReview") : say("panels.missingSuggestions");
        body.append(missing);
      }
      if (activeTab === "suggestions") renderSuggestions(review);
      else renderComments(review);
      markShown();
      scroller.scrollTop = scrollTop;
      const again = typing && replyBoxOf(typing.dataset["thread"]!);
      if (!again?.value) return;
      again.focus({ preventScroll: true });
      again.setSelectionRange(...caret!);
    };
    const replyBoxOf = (threadId: string): HTMLTextAreaElement | undefined =>
      [...body.querySelectorAll<HTMLTextAreaElement>("textarea")].find((ta) => ta.dataset["thread"] === threadId);
    replyTo = (threadId): void => {
      showReview("comments");
      const box = replyBoxOf(threadId);
      box?.parentElement!.classList.add("open");
      box?.focus({ preventScroll: !!touchBar && isShownByUs() });
      if (box && touchBar) intoPane(box);
    };
    draftReply = (threadId, draft): boolean => {
      if (replies.has(threadId) || !editor.getReview().threads.some((t) => t.id === threadId)) return false;
      replies.set(threadId, draft);
      showReview("comments");
      build();
      bringIntoPane(replyBoxOf(threadId)!);
      return true;
    };
    // Not scrollIntoView, which also scrolls what the pane is still sliding into.
    const bringIntoPane = (what: HTMLElement): void => {
      if (touchBar) return intoPane(what);
      const top = what.getBoundingClientRect().top - body.getBoundingClientRect().top;
      if (top < 0 || top > body.clientHeight - 60) body.scrollTop += top - body.clientHeight / 2;
    };
    showThread = (threadId): void => {
      shown = threadId;
      showReview("comments");
      markShown(); // not build(), which would take the keyboard from an empty reply
      const card = body.querySelector<HTMLElement>(".cw-thread.shown");
      if (card) bringIntoPane(card);
    };
    body.addEventListener("click", (e) => {
      const card = (e.target as HTMLElement).closest<HTMLElement>(".cw-thread");
      if (!card || card.dataset["thread"] === shown) return;
      shown = null;
      markShown();
    });
    /** Replies that can't be sent any more. */
    const handBack = (): void => {
      const { threads } = editor.getReview();
      for (const [id, { text, why, onSettled }] of replies) {
        if (mayComment() && threads.some((t) => t.id === id)) continue;
        replies.delete(id);
        showNotice(why ?? NOT_SENT, "warning", 0, text, onSettled);
      }
    };
    tabSug.addEventListener("click", () => { activeTab = "suggestions"; build(); });
    tabCom.addEventListener("click", () => { activeTab = "comments"; build(); });

    let open = false;
    const setOpen = (v: boolean): void => {
      if (v && touchBar && touchLayoutOf(shell.root) !== "tablet" && shell.root.querySelector(".cw-inspector.open")) toggleInspector();
      open = v;
      reviewEl.classList.toggle("open", v);
      reviewBtn.classList.toggle("active", v);
      if (v) build();
      else shown = null;
    };
    toggleReview = (): void => setOpen(!open);
    showReview = (tab): void => {
      if (open && activeTab === tab) return;
      activeTab = tab;
      setOpen(true);
    };
    refreshReview = (): void => {
      if (replies.size > 0) queueMicrotask(handBack); // once the review layer is whole again, if it is being replaced
      if (open) build();
    };
    if (runtime.view?.reviewPane) setOpen(true); // closed by default; embedder can open it
  }

  // ---- Inspector (Move 2): right-docked, selection-aware property sheet ------
  // Text + Paragraph + Table + Page + Object (image/shape) sections; every control
  // applies LIVE as one undoable edit (no Apply button). Each section covers the
  // common levers; the matching dialog stays as the advanced fallback (colour,
  // effects, borders, page background, anchor offsets) per the parity rule, so no
  // dialog is deleted.
  //
  // Information architecture: a breadcrumb scope trail (Page › Table › Cell ›
  // Paragraph › Text) heads the panel; below it the sections render outer→inner and
  // each is a collapsible disclosure whose collapsed header keeps a live one-line
  // value summary (collapsing costs the controls, never the information). Default
  // expansion follows the selection's tightest scope; a manual toggle wins and
  // persists. See the machinery block below.
  {
    const inspectorEl = shell.inspector;
    const head = el("div", "cw-insp-head");
    const title = el("span", "cw-insp-title");
    title.textContent = say("ribbon.inspector");
    const closeBtn = el("button", "cw-insp-close");
    closeBtn.innerHTML = "×";
    closeBtn.title = say("panels.closeInspector");
    closeBtn.setAttribute("aria-label", say("panels.closeInspector"));
    closeBtn.addEventListener("click", () => toggleInspector());
    head.append(title, closeBtn);
    const bodyEl = el("div", "cw-insp-body");
    inspectorEl.append(head, bodyEl);

    const toPt = (px: number): number => Math.round(sharedPxToPt(px) * 2) / 2;
    const fromPt = (pt: number): number => sharedPtToPx(pt);

    // ---- Information architecture (Move 2 restructure) ----------------------
    // Every section is a collapsible disclosure. A COLLAPSED header still shows a
    // live one-line value summary of its own state (Text → "Calibri · 12 · Bold"),
    // so collapsing costs the user the CONTROLS but never the INFORMATION. Default
    // expansion follows the selection's tightest scope (so "Page collapsed by
    // default" falls out as a consequence, not a special case); a manual toggle
    // wins over that rule and PERSISTS (localStorage — the same convention as the
    // colour/shape recents) so the panel never fights the user.
    const OVERRIDE_KEY = "cw:inspector:collapse";
    const loadOverrides = (): Record<string, boolean> => {
      try {
        const raw = localStorage.getItem(OVERRIDE_KEY);
        const o: unknown = raw ? JSON.parse(raw) : {};
        return o && typeof o === "object" ? (o as Record<string, boolean>) : {};
      } catch {
        return {};
      }
    };
    const sectionOverrides = loadOverrides();
    const persistOverrides = (): void => {
      try { localStorage.setItem(OVERRIDE_KEY, JSON.stringify(sectionOverrides)); } catch { /* storage optional */ }
    };
    // The section whose scope the selection most tightly addresses — set per
    // rebuild. Its section is expanded by default; ancestors collapse.
    let tightestSection = "Page";
    const isExpanded = (name: string): boolean =>
      name in sectionOverrides ? !!sectionOverrides[name] : name === tightestSection;
    const toggleSection = (name: string): void => {
      sectionOverrides[name] = !isExpanded(name);
      persistOverrides();
      rebuild();
    };
    // A collapsible section. `summary` shows in the header while collapsed; the
    // returned element is the body the caller appends rows into. Callers early-out
    // (skip building rows) when `expanded` is false — the summary already carries
    // the information.
    /** The names in English are what is remembered about them. */
    const sectionLabel = (name: string): string =>
      name === "Page" ? say("panels.page") : name === "Table" ? say("ribbon.table") : name === "Paragraph" ? say("ribbon.paragraph") : name === "Text" ? say("ribbon.text")
        : name === "Shape" ? say("ribbon.groupShape") : say("panels.image");
    const insSection = (name: string, summary: string, expanded: boolean): HTMLElement => {
      const s = el("div", "cw-insp-section" + (expanded ? "" : " collapsed"));
      const h = el("button", "cw-insp-sec-head");
      (h as HTMLButtonElement).type = "button";
      h.setAttribute("aria-expanded", String(expanded));
      const chev = el("span", "cw-insp-chevron");
      chev.innerHTML = chevron(false);
      const t = el("span", "cw-insp-sec-title");
      t.textContent = sectionLabel(name);
      const sum = el("span", "cw-insp-sec-summary");
      sum.textContent = summary;
      h.append(chev, t, sum);
      h.addEventListener("click", () => toggleSection(name));
      const body = el("div", "cw-insp-sec-body");
      s.append(h, body);
      bodyEl.append(s);
      return body;
    };
    const insRow = (parent: HTMLElement, label: string | null, ...controls: HTMLElement[]): void => {
      const r = el("div", "cw-insp-row");
      if (label !== null) { const l = el("span", "cw-insp-label"); l.textContent = label; r.append(l); }
      for (const c of controls) r.append(c);
      parent.append(r);
    };
    const insSelect = (opts: { value: string; label: string }[], value: string, onChange: (v: string) => void): HTMLSelectElement => {
      const s = document.createElement("select");
      for (const o of opts) { const op = document.createElement("option"); op.value = o.value; op.textContent = o.label; s.append(op); }
      s.value = value;
      s.addEventListener("change", () => { onChange(s.value); editor.focus(); });
      return s;
    };
    const insNumber = (value: number, min: number, max: number, onCommit: (n: number) => void): HTMLInputElement => {
      const i = document.createElement("input");
      i.type = "number"; i.lang = "en"; i.min = String(min); i.max = String(max); i.step = "1";
      i.value = String(value);
      i.addEventListener("change", () => { const n = Number(i.value); if (Number.isFinite(n)) onCommit(n); editor.focus(); });
      return i;
    };
    // A decimal-stepped numeric input (page margins in inches etc.).
    const insDecimal = (value: number, min: number, max: number, step: number, onCommit: (n: number) => void): HTMLInputElement => {
      const i = document.createElement("input");
      i.type = "number"; i.lang = "en"; i.min = String(min); i.max = String(max); i.step = String(step);
      i.value = String(value);
      i.addEventListener("change", () => { const n = Number(i.value); if (Number.isFinite(n)) onCommit(n); editor.focus(); });
      return i;
    };
    // Two controls side-by-side in one row cell (e.g. Top/Bottom margins).
    const insPair = (a: HTMLElement, b: HTMLElement): HTMLElement => {
      const w = el("div", "cw-insp-pair");
      w.append(a, b);
      return w;
    };
    const insToggles = (defs: { label: string; title: string; on: boolean; onClick: () => void }[]): HTMLElement => {
      const wrap = el("div", "cw-insp-btns");
      for (const d of defs) {
        const b = el("button", "cw-insp-tgl");
        b.textContent = d.label;
        b.title = d.title;
        if (d.on) b.classList.add("on");
        b.addEventListener("mousedown", (e) => e.preventDefault());
        b.addEventListener("click", () => { d.onClick(); editor.focus(); });
        wrap.append(b);
      }
      return wrap;
    };

    const textSummary = (f: ReturnType<typeof editor.currentFormat>): string => {
      const fam = (f.fontFamily ?? "").split(",")[0]!.trim() || say("panels.default");
      const flags: string[] = [];
      if (f.bold) flags.push(say("panels.bold"));
      if (f.italic) flags.push(say("panels.italic"));
      if (f.underline) flags.push(say("panels.underline"));
      if (f.strikethrough) flags.push(say("panels.struck"));
      return `${fam} · ${toPt(f.fontSizePx ?? 16)} · ${flags.length ? flags.join(" ") : say("panels.regular")}`;
    };
    const buildTextSection = (f: ReturnType<typeof editor.currentFormat>): void => {
      const expanded = isExpanded("Text");
      const sec = insSection("Text", textSummary(f), expanded);
      if (!expanded) return;
      const fams = toolbarFonts(config.fonts).map((x) => ({ value: x.value, label: x.label }));
      let famVal = fams.find((x) => x.value.toLowerCase() === (f.fontFamily ?? "").toLowerCase())?.value;
      // A font of the document that the list lacks is shown by its name.
      if (famVal === undefined && f.fontFamily) fams.push({ value: (famVal = f.fontFamily), label: firstFamilyToken(f.fontFamily) });
      famVal ??= fams[0]?.value ?? "";
      insRow(sec, say("ribbon.font"), insSelect(fams, famVal, (v) => editor.setCharStyle({ fontFamily: v })));
      insRow(sec, say("panels.sizePt"), insNumber(toPt(f.fontSizePx ?? 16), 6, 72, (pt) => editor.setCharStyle({ fontSizePx: Math.min(96, Math.max(6, fromPt(pt))) })));
      insRow(sec, say("ribbon.style"), insToggles([
        { label: "B", title: say("panels.bold"), on: f.bold, onClick: () => editor.toggleStyle("bold") },
        { label: "I", title: say("panels.italic"), on: f.italic, onClick: () => editor.toggleStyle("italic") },
        { label: "U", title: say("panels.underline"), on: f.underline, onClick: () => editor.toggleStyle("underline") },
        { label: "S", title: say("ribbon.strikethrough"), on: f.strikethrough, onClick: () => editor.toggleStyle("strikethrough") },
      ]));
      insRow(sec, say("panels.capitals"), insToggles([
        { label: "AB", title: say("ribbon.allCaps"), on: f.caps, onClick: () => editor.setCharStyle({ caps: !f.caps }) },
        { label: "Ab", title: say("ribbon.smallCaps"), on: f.smallCaps, onClick: () => editor.setCharStyle({ smallCaps: !f.smallCaps }) },
      ]));
    };

    const ALIGNED = {
      left: () => ({ letter: say("panels.letterLeft"), name: say("common.left"), table: say("panels.tableLeft"), object: say("panels.objectLeft") }),
      center: () => ({ letter: say("panels.letterCenter"), name: say("common.center"), table: say("panels.tableCenter"), object: say("panels.objectCenter") }),
      right: () => ({ letter: say("panels.letterRight"), name: say("common.right"), table: say("panels.tableRight"), object: say("panels.objectRight") }),
      justify: () => ({ letter: say("panels.letterJustify"), name: say("panels.justify") }),
    };
    const lineLabel = (lh: number): string =>
      lh === 1 ? say("panels.lineSingle") : lh === 2 ? say("panels.lineDouble") : formatNumber(lh, false);
    const paragraphSummary = (f: ReturnType<typeof editor.currentFormat>, ps: ParaStyle | null): string => {
      const lh = ps?.lineHeight ?? 1;
      return say("panels.paragraphSummary", { align: ALIGNED[f.align ?? "left"]().name, line: lineLabel(lh), before: toPt(ps?.spaceBeforePx ?? 0), after: toPt(ps?.spaceAfterPx ?? 0) });
    };
    const buildParagraphSection = (f: ReturnType<typeof editor.currentFormat>): void => {
      const ps = editor.currentParaStyle();
      const expanded = isExpanded("Paragraph");
      const sec = insSection("Paragraph", paragraphSummary(f, ps), expanded);
      if (!expanded) return;
      const aligns = (["left", "center", "right", "justify"] as const);
      insRow(sec, say("panels.align"), insToggles(aligns.map((a) => ({
        label: ALIGNED[a]().letter, title: ALIGNED[a]().name, on: f.align === a, onClick: () => editor.align(a),
      }))));
      const lh = ps?.lineHeight ?? 1;
      insRow(sec, say("panels.lineSpacing"), insSelect(
        [{ value: "1", label: say("panels.lineSingle") }, { value: "1.15", label: formatNumber(1.15) }, { value: "1.5", label: formatNumber(1.5) }, { value: "2", label: say("panels.lineDouble") }],
        String(lh),
        (v) => {
          // Clearing lineRule/lineHeightPx via Object.assign (exactOptionalPropertyTypes).
          const patch: Partial<ParaStyle> = { lineHeight: Number(v) };
          Object.assign(patch, { lineRule: undefined, lineHeightPx: undefined });
          editor.dispatch(setParaProps(patch));
        },
      ));
      insRow(sec, say("panels.beforePt"), insNumber(toPt(ps?.spaceBeforePx ?? 0), 0, 200, (pt) => editor.dispatch(setParaProps({ spaceBeforePx: fromPt(Math.max(0, pt)) }))));
      insRow(sec, say("panels.afterPt"), insNumber(toPt(ps?.spaceAfterPx ?? 0), 0, 200, (pt) => editor.dispatch(setParaProps({ spaceAfterPx: fromPt(Math.max(0, pt)) }))));
    };

    // ---- Page / Section (live page-setup levers) ----------------------------
    // The common levers, applied live (no Apply); size/orientation/margins/columns.
    // The Page Layout dialog stays the advanced fallback (borders, page colour,
    // header/footer distance, line numbering) per the parity rule.
    const PL_SIZES: Record<string, { w: number; h: number }> = {
      Letter: { w: 816, h: 1056 },
      A4: { w: 794, h: 1123 },
      Legal: { w: 816, h: 1344 },
    };
    const PL_MARGINS: Record<string, number> = { Normal: 96, Narrow: 48, Wide: 144 };
    const applyPage = (mut: (g: ReturnType<typeof pageSetupAt>) => void): void => {
      const base = pageSetupAt({ doc: editor.getDocument(), selection: editor.getSelection() });
      mut(base);
      editor.dispatch(applyPageSetup(base));
    };
    const pageSizeName = (geo: ReturnType<typeof pageSetupAt>): string =>
      Object.keys(PL_SIZES).find((k) => {
        const s = PL_SIZES[k]!;
        return (s.w === geo.pageWidthPx && s.h === geo.pageHeightPx) || (s.h === geo.pageWidthPx && s.w === geo.pageHeightPx);
      }) ?? "Custom";
    const pageSummary = (geo: ReturnType<typeof pageSetupAt>): string => {
      const orient = geo.pageWidthPx > geo.pageHeightPx ? say("panels.landscape") : say("panels.portrait");
      const cm = Math.round((geo.marginPx.top / PX_PER_INCH) * 2.54 * 10) / 10;
      return say("panels.cm", { size: pageSizeName(geo) === "Custom" ? say("panels.customSize") : pageSizeName(geo), orientation: orient, cm });
    };
    const buildPageSection = (): void => {
      const geo = pageSetupAt({ doc: editor.getDocument(), selection: editor.getSelection() });
      const expanded = isExpanded("Page");
      const sec = insSection("Page", pageSummary(geo), expanded);
      if (!expanded) return;
      const landscape = geo.pageWidthPx > geo.pageHeightPx;
      const sizeName = pageSizeName(geo);
      insRow(sec, say("ribbon.size"), insSelect(
        [...Object.keys(PL_SIZES).map((k) => ({ value: k, label: k })), { value: "Custom", label: say("panels.customSize") }],
        sizeName,
        (v) => {
          const s = PL_SIZES[v];
          if (!s) return;
          applyPage((g) => { g.pageWidthPx = landscape ? s.h : s.w; g.pageHeightPx = landscape ? s.w : s.h; });
        },
      ));
      insRow(sec, say("panels.orientation"), insToggles([
        { label: say("panels.portrait"), title: say("panels.portrait"), on: !landscape, onClick: () => { if (landscape) applyPage((g) => { [g.pageWidthPx, g.pageHeightPx] = [g.pageHeightPx, g.pageWidthPx]; }); } },
        { label: say("panels.landscape"), title: say("panels.landscape"), on: landscape, onClick: () => { if (!landscape) applyPage((g) => { [g.pageWidthPx, g.pageHeightPx] = [g.pageHeightPx, g.pageWidthPx]; }); } },
      ]));
      insRow(sec, say("panels.margins"), insToggles(Object.keys(PL_MARGINS).map((k) => ({
        label: k === "Narrow" ? say("panels.marginsNarrow") : k === "Wide" ? say("panels.marginsWide") : say("panels.marginsNormal"),
        title: k === "Narrow" ? say("panels.marginsNarrowTip") : k === "Wide" ? say("panels.marginsWideTip") : say("panels.marginsNormalTip"), on: false,
        onClick: () => { const m = PL_MARGINS[k]!; applyPage((g) => { g.marginPx = { top: m, right: m, bottom: m, left: m }; }); },
      }))));
      const unit = lengthUnit();
      const shown = (px: number): number => Number(formatUnit(px, unit));
      const most = unit === "cm" ? 15 : 6;
      insRow(sec, say("panels.topBottom"), insPair(
        insDecimal(shown(geo.marginPx.top), 0, most, 0.1, (v) => applyPage((g) => { g.marginPx = { ...g.marginPx, top: Math.round(unitToPx(v, unit)) }; })),
        insDecimal(shown(geo.marginPx.bottom), 0, most, 0.1, (v) => applyPage((g) => { g.marginPx = { ...g.marginPx, bottom: Math.round(unitToPx(v, unit)) }; })),
      ));
      insRow(sec, say("panels.leftRight"), insPair(
        insDecimal(shown(geo.marginPx.left), 0, most, 0.1, (v) => applyPage((g) => { g.marginPx = { ...g.marginPx, left: Math.round(unitToPx(v, unit)) }; })),
        insDecimal(shown(geo.marginPx.right), 0, most, 0.1, (v) => applyPage((g) => { g.marginPx = { ...g.marginPx, right: Math.round(unitToPx(v, unit)) }; })),
      ));
      const colCount = geo.columns?.count ?? 1;
      insRow(sec, say("ribbon.columns"), insSelect(
        [1, 2, 3].map((n) => ({ value: String(n), label: String(n) })),
        String(Math.min(3, colCount)),
        (v) => {
          const n = Number(v);
          applyPage((g) => { g.columns = n <= 1 ? null : { count: n, gapPx: g.columns?.gapPx ?? 36, sep: g.columns?.sep ?? false }; });
        },
      ));
    };

    // ---- Table (live cell / row / table levers) -----------------------------
    // Shown when the caret is in a table cell: cell vertical alignment + text
    // direction, row height + flags, and table width / alignment / indent — each
    // applied live to the caret's cell or its table. Borders & Shading stays in the
    // dialog (advanced fallback) per the parity rule.
    const buildTableSection = (): void => {
      const doc = editor.getDocument();
      const sel = editor.getSelection();
      const loc = sel ? locateParagraph(doc, sel.focus.blockId) : null;
      if (!loc || loc.kind !== "cell") return;
      const table = containerListOf(doc, loc.where)[loc.bi] as TableBlock | undefined;
      if (!table || table.kind !== "table") return;
      const row: { cells: TableCell[]; props?: RowProps } | undefined = table.rows[loc.ri];
      const cell: TableCell | undefined = row?.cells[loc.ci];
      const rowCount = table.rows.length;
      const colCount = table.rows.reduce((m, r) => Math.max(m, r.cells.length), 0);
      const lined = withTableLines(table);
      const hasBorders = !!lined.defaultBorders?.top ||
        lined.rows.some((r) => r.cells.some((c) => { const b = c.borders; return !!b && !!(b.top || b.bottom || b.left || b.right); }));
      const expanded = isExpanded("Table");
      const sec = insSection("Table", `${rowCount}×${colCount} · ${hasBorders ? say("panels.grid") : say("panels.noBorders")}`, expanded);
      if (!expanded) return;

      // Cell vertical alignment (top = clear, since it's the default).
      const vAlign = cell?.vAlign ?? "top";
      insRow(sec, say("panels.cell"), insToggles((["top", "center", "bottom"] as const).map((a) => ({
        label: a === "top" ? say("common.top") : a === "center" ? say("panels.cellMiddle") : say("common.bottom"),
        title: a === "top" ? say("panels.cellTop") : a === "center" ? say("panels.cellCenter") : say("panels.cellBottom"), on: vAlign === a,
        onClick: () => editor.dispatch(setCellVAlignCmd(a === "top" ? null : a)),
      }))));

      // Cell text direction (horizontal = clear).
      const dirRaw = cell?.textDirection;
      const dir = dirRaw === "tbRl" || dirRaw === "btLr" ? dirRaw : "lrTb";
      insRow(sec, say("panels.textDirection"), insSelect(
        [{ value: "lrTb", label: say("panels.horizontal") }, { value: "tbRl", label: say("panels.rotate90") }, { value: "btLr", label: say("panels.rotate270") }],
        dir,
        (v) => editor.dispatch(setCellTextDirectionCmd(v === "lrTb" ? null : (v as "tbRl" | "btLr"))),
      ));

      // Row height rule + value.
      const h = row?.props?.height ?? null;
      insRow(sec, say("panels.rowHeight"), insSelect(
        [{ value: "none", label: say("panels.heightAuto") }, { value: "atLeast", label: say("panels.atLeast") }, { value: "exact", label: say("panels.exactly") }],
        h ? h.rule : "none",
        (v) => {
          if (v === "none") editor.dispatch(setRowHeightAtSelectionCmd(null));
          else editor.dispatch(setRowHeightAtSelectionCmd({ value: h && h.value > 0 ? h.value : 40, rule: v as "atLeast" | "exact" }));
        },
      ));
      if (h) insRow(sec, say("panels.heightPx"), insNumber(Math.round(h.value), 1, 2000, (n) => {
        if (n > 0) editor.dispatch(setRowHeightAtSelectionCmd({ value: n, rule: h.rule }));
      }));

      // Row flags.
      insRow(sec, say("panels.tableRow"), insToggles([
        { label: say("panels.keepRow"), title: say("panels.keepRowTip"), on: !!row?.props?.cantSplit, onClick: () => editor.dispatch(setRowPropsCmd({ cantSplit: !row?.props?.cantSplit })) },
        { label: say("panels.headerRow"), title: say("panels.headerRowTip"), on: !!row?.props?.repeatHeader, onClick: () => editor.dispatch(setRowPropsCmd({ repeatHeader: !row?.props?.repeatHeader })) },
      ]));

      // Table preferred width.
      const pw = table.preferredWidth ?? null;
      const wUnit = pw ? (pw.type === "pct" ? "pct" : "in") : "full";
      insRow(sec, say("panels.width"), insSelect(
        [{ value: "full", label: say("panels.fullWidth") }, { value: "pct", label: say("panels.ofPage") }, { value: "in", label: say("panels.inches") }],
        wUnit,
        (v) => {
          if (v === "full") editor.dispatch(setTablePreferredWidthAtSelectionCmd(null));
          else if (v === "pct") editor.dispatch(setTablePreferredWidthAtSelectionCmd({ type: "pct", value: pw?.type === "pct" ? pw.value : 50 }));
          else editor.dispatch(setTablePreferredWidthAtSelectionCmd({ type: "px", value: pw?.type === "px" ? pw.value : PX_PER_INCH * 4 }));
        },
      ));
      if (pw?.type === "pct") insRow(sec, say("panels.width2"), insNumber(Math.round(pw.value), 5, 100, (n) => editor.dispatch(setTablePreferredWidthAtSelectionCmd({ type: "pct", value: Math.min(100, Math.max(5, n)) }))));
      else if (pw?.type === "px") {
        const unit = lengthUnit(); // the one that the row is labelled with, when the value comes
        insRow(sec, say("panels.width3", { unit }), insDecimal(Number(formatUnit(pw.value, unit)), 0.5, 60, 0.1, (n) => editor.dispatch(setTablePreferredWidthAtSelectionCmd({ type: "px", value: Math.round(unitToPx(n, unit)) }))));
      }

      // Table alignment.
      const tAlign = table.align ?? "left";
      insRow(sec, say("panels.align"), insToggles((["left", "center", "right"] as const).map((a) => ({
        label: ALIGNED[a]().letter, title: ALIGNED[a]().table, on: tAlign === a,
        onClick: () => editor.dispatch(setTableAlignAtSelectionCmd(a)),
      }))));

      // Table indent from the leading edge.
      insRow(sec, say("panels.indentPx"), insNumber(Math.round(table.indentPx ?? 0), 0, 400, (n) => editor.dispatch(setTablePropsAtSelectionCmd({ indentPx: n > 0 ? n : null }))));
    };

    // ---- Object (selected image / shape: size, wrap, align, rotation) --------
    // Live size/wrap/align/rotation for the object-selected image or drawing shape,
    // routed to setImageProps / setShapeProps by kind. Fill/stroke/geometry stay on
    // the object's floating toolbar; the Shape Size & Position dialog remains the
    // advanced fallback for exact anchor offsets.
    const applyObject = (patch: { widthPx?: number; heightPx?: number; align?: "left" | "center" | "right"; wrap?: "block" | "square"; rotation?: number }): void => {
      const id = editor.getSelectedObject();
      const props = editor.getSelectedObjectProps();
      if (!id || !props) return;
      editor.dispatch(props.kind === "shape" ? setShapeProps(id, patch) : setImageProps(id, patch));
    };
    const buildObjectSection = (kind: "image" | "shape"): void => {
      const p = editor.getSelectedObjectProps();
      if (!p) {
        insEmpty(say("panels.useTheToolbar"));
        return;
      }
      const name = kind === "shape" ? "Shape" : "Image";
      const summary = say(p.wrap === "square" ? "panels.wrapSquare" : "panels.wrapInline", { width: Math.round(p.widthPx), height: Math.round(p.heightPx) });
      const expanded = isExpanded(name);
      const sec = insSection(name, summary, expanded);
      if (!expanded) return;
      insRow(sec, say("panels.sizePx"), insPair(
        insNumber(Math.round(p.widthPx), 8, 4000, (n) => applyObject({ widthPx: Math.max(8, n) })),
        insNumber(Math.round(p.heightPx), 8, 4000, (n) => applyObject({ heightPx: Math.max(8, n) })),
      ));
      insRow(sec, say("panels.wrap"), insToggles([
        { label: say("panels.inline"), title: say("panels.inLineWithText"), on: p.wrap === "block", onClick: () => applyObject({ wrap: "block" }) },
        { label: say("panels.float"), title: say("panels.floatTip"), on: p.wrap === "square", onClick: () => applyObject({ wrap: "square" }) },
      ]));
      insRow(sec, say("panels.align"), insToggles((["left", "center", "right"] as const).map((a) => ({
        label: ALIGNED[a]().letter, title: ALIGNED[a]().object, on: p.align === a, onClick: () => applyObject({ align: a }),
      }))));
      insRow(sec, say("panels.rotation"), insNumber(Math.round(p.rotation), 0, 359, (n) => applyObject({ rotation: ((Math.round(n) % 360) + 360) % 360 })));
    };

    const insEmpty = (text: string): void => {
      const e = el("div", "cw-insp-empty");
      e.textContent = text;
      bodyEl.append(e);
    };

    // --- breadcrumb scope trail + scope-changing selection helpers -----------
    // Clicking a crumb CHANGES the selection to that scope (via the existing
    // setSelection primitive), which re-derives the tightest-scope expansion — so
    // "click Table → whole table selected → Table section expands" falls out.
    const runsLen = (b: { kind?: string; runs?: { text?: string }[] } | null | undefined): number =>
      b && b.kind === "paragraph" && b.runs ? b.runs.reduce((n, r) => n + (r.text ? r.text.length : 0), 0) : 0;
    const firstParaOf = (cell: TableCell | undefined): { id: string } | null =>
      (cell?.blocks.find((b) => b.kind === "paragraph") as { id: string } | undefined) ?? null;
    const lastParaOf = (cell: TableCell | undefined): { id: string; kind?: string; runs?: { text?: string }[] } | null => {
      const ps = cell?.blocks.filter((b) => b.kind === "paragraph") as { id: string; kind?: string; runs?: { text?: string }[] }[] | undefined;
      return ps && ps.length ? ps[ps.length - 1]! : null;
    };
    const selectTable = (table: TableBlock | undefined): void => {
      if (!table) return;
      const first = firstParaOf(table.rows[0]?.cells[0]);
      const lastRow = table.rows[table.rows.length - 1];
      const last = lastParaOf(lastRow?.cells[(lastRow?.cells.length ?? 1) - 1]);
      if (!first || !last) return;
      editor.setSelection({ anchor: { blockId: first.id, offset: 0 }, focus: { blockId: last.id, offset: runsLen(last) } });
    };
    const selectCell = (cell: TableCell | undefined): void => {
      const p = firstParaOf(cell);
      if (p) editor.setSelection({ anchor: { blockId: p.id, offset: 0 }, focus: { blockId: p.id, offset: 0 } });
    };
    const buildBreadcrumb = (
      scope: "object" | "table" | "text" | "page",
      f: ReturnType<typeof editor.currentFormat>,
      doc: Document,
      loc: ReturnType<typeof locateParagraph> | null,
    ): void => {
      const focus = editor.getSelection()?.focus ?? null;
      const paraBlock = focus ? (paragraphsOf(doc).find((p) => p.id === focus.blockId) ?? null) : null;
      const crumbs: { label: string; action: (() => void) | null }[] = [];
      if (scope === "object") {
        crumbs.push({ label: f.shapeSelected ? say("ribbon.groupShape") : say("panels.image"), action: null });
      } else {
        crumbs.push({ label: say("panels.page"), action: () => editor.setSelection(null) });
        if (scope === "table" && loc?.kind === "cell") {
          const table = containerListOf(doc, loc.where)[loc.bi] as TableBlock | undefined;
          crumbs.push({ label: say("ribbon.table"), action: () => selectTable(table) });
          crumbs.push({ label: say("panels.cell"), action: () => selectCell(table?.rows[loc.ri]?.cells[loc.ci]) });
        }
        if (paraBlock) {
          crumbs.push({ label: say("ribbon.paragraph"), action: () => editor.setSelection({ anchor: { blockId: paraBlock.id, offset: 0 }, focus: { blockId: paraBlock.id, offset: runsLen(paraBlock) } }) });
        }
        if (focus) crumbs.push({ label: say("ribbon.text"), action: () => editor.setSelection({ anchor: { ...focus }, focus: { ...focus } }) });
      }
      const rowEl = el("div", "cw-insp-crumbs");
      crumbs.forEach((c, i) => {
        if (i > 0) { const s = el("span", "cw-insp-crumb-sep"); s.textContent = "›"; rowEl.append(s); }
        const b = el("button", "cw-insp-crumb" + (i === crumbs.length - 1 ? " current" : ""));
        (b as HTMLButtonElement).type = "button";
        b.textContent = c.label;
        if (c.action) {
          b.addEventListener("mousedown", (e) => e.preventDefault());
          b.addEventListener("click", () => { c.action?.(); editor.focus(); });
        }
        rowEl.append(b);
      });
      bodyEl.append(rowEl);
    };

    let inspOpen = false;
    const rebuild = (): void => {
      bodyEl.textContent = "";
      const f = editor.currentFormat();
      const doc = editor.getDocument();
      const sel = editor.getSelection();
      const loc = sel ? locateParagraph(doc, sel.focus.blockId) : null;
      // Tightest scope the selection addresses (drives default expansion + the
      // breadcrumb). Table wins over text for a caret in a cell, per the IA spec.
      const scope: "object" | "table" | "text" | "page" =
        f.imageSelected || f.shapeSelected ? "object" : f.inTable ? "table" : sel ? "text" : "page";
      tightestSection = scope === "object" ? (f.shapeSelected ? "Shape" : "Image")
        : scope === "table" ? "Table" : scope === "text" ? "Text" : "Page";
      title.textContent = scope === "object" ? sectionLabel(tightestSection) : say("ribbon.inspector");
      buildBreadcrumb(scope, f, doc, loc);
      if (scope === "object") { buildObjectSection(f.shapeSelected ? "shape" : "image"); return; }
      // Sections outer → inner: Page, Table, Paragraph, Text (only applicable ones).
      buildPageSection();
      if (scope === "table") buildTableSection();
      if (scope === "text" || scope === "table") { buildParagraphSection(f); buildTextSection(f); }
    };
    refreshInspector = (): void => {
      if (!inspOpen) return;
      // Don't clobber a field the user is mid-edit in; toggle buttons rebuild fine.
      const ae = document.activeElement;
      if (ae && inspectorEl.contains(ae) && (ae.tagName === "INPUT" || ae.tagName === "SELECT")) return;
      rebuild();
    };
    const setInspectorOpen = (v: boolean): void => {
      // On a phone the two are in the same place.
      if (v && touchBar && touchLayoutOf(shell.root) !== "tablet" && shell.root.querySelector(".cw-review.open")) toggleReview();
      inspOpen = v;
      inspectorEl.classList.toggle("open", v);
      inspectorBtn.classList.toggle("active", v);
      if (v) rebuild();
    };
    toggleInspector = (): void => setInspectorOpen(!inspOpen);
    // Closed by default; opened via the Inspector header button.
  }

  // Collapse / expand the ribbon body (keeps the tab strip). A pinned chevron
  // on the right of the tab strip toggles it; clicking any tab re-pins.
  const collapseBtn = el("button", "rib-tab");
  // headerReview carries the single margin-left:auto that pushes the right
  // cluster to the corner; the collapse chevron just sits after it with a gap.
  collapseBtn.style.marginLeft = "6px";
  collapseBtn.innerHTML = chevron(true);
  const setCollapsed = (v: boolean): void => {
    toolbar.classList.toggle("collapsed", v);
    collapseBtn.innerHTML = chevron(!v);
    collapseBtn.title = v ? say("ribbon.pinTheRibbon") : say("ribbon.collapseRibbon");
    foldGroups(); // now with a width
  };
  collapseBtn.addEventListener("click", () => setCollapsed(!toolbar.classList.contains("collapsed")));
  window.addEventListener("keydown", (e) => {
    if ((e.ctrlKey || e.metaKey) && e.key === "F1" && surfaces.ownsEvent(e)) {
      e.preventDefault();
      setCollapsed(!toolbar.classList.contains("collapsed"));
    }
  }, { signal: teardown.signal });
  setCollapsed(false);
  identRow.appendChild(collapseBtn); // identity row, far right (after the mode controls)

  // ===== customizeRibbon: reorder/remove built-ins + add custom tabs/buttons ===
  if (runtime.customizeRibbon) {
    const warn = (what: string, id: string): void =>
      console.warn(`[canvas-word] customizeRibbon: ${what} "${id}" not found`);
    // DOM is the source of truth for order; these read current ids in order.
    const tabOrder = (): string[] =>
      [...tabScroll.children].map((c) => (c as HTMLElement).dataset?.["ribbonTab"]).filter((x): x is string => !!x);
    const groupOrder = (tabId: string): string[] => {
      const panel = ribTabsById.get(tabId)?.panel;
      return panel
        ? [...panel.querySelectorAll(":scope > .rib-group")]
            .map((g) => (g as HTMLElement).dataset["ribbonGroup"])
            .filter((x): x is string => !!x)
        : [];
    };
    const itemOrder = (groupId: string): string[] => {
      const g = ribGroupsById.get(groupId)?.groupEl;
      return g
        ? [...g.querySelectorAll("[data-ribbon-item]")]
            .map((e) => (e as HTMLElement).dataset["ribbonItem"])
            .filter((x): x is string => !!x)
        : [];
    };
    const dropSync = (target: HTMLElement): void => {
      for (let i = toggleButtons.length - 1; i >= 0; i--) if (toggleButtons[i]!.el === target) toggleButtons.splice(i, 1);
      for (let i = enableButtons.length - 1; i >= 0; i--) if (enableButtons[i]!.el === target) enableButtons.splice(i, 1);
    };
    const buildCustomButton = (spec: RibbonButtonSpec): HTMLButtonElement => {
      const b = el("button", "rib-btn");
      if (spec.icon !== undefined) b.innerHTML = spec.icon;
      else {
        const s = el("span");
        s.textContent = spec.label ?? "";
        b.appendChild(s);
      }
      if (spec.tooltip) b.title = spec.tooltip;
      b.setAttribute("aria-label", spec.tooltip || spec.label || spec.id); // accessible name for custom buttons
      b.dataset["ribbonItem"] = spec.id;
      b.addEventListener("mousedown", (e) => e.preventDefault());
      b.addEventListener("click", () => {
        try {
          if (ribbonCtx) spec.onClick(ribbonCtx);
        } catch (err) {
          console.error("[canvas-word] custom ribbon button onClick threw", err);
        }
      });
      if (spec.active) toggleButtons.push({ el: b, active: spec.active });
      if (spec.enabled) enableButtons.push({ el: b, enabled: spec.enabled, title: spec.tooltip ?? "" });
      return b;
    };
    const api: RibbonApi = {
      tabs: () => tabOrder(),
      groups: (tabId) => groupOrder(tabId),
      items: (groupId) => itemOrder(groupId),
      addTab: (spec) => {
        if (ribTabsById.has(spec.id)) return warn("tab (already exists)", spec.id);
        const beforeId = anchorBeforeId(tabOrder(), spec, spec.id);
        const ref = (beforeId ? ribTabsById.get(beforeId)?.btn : null) ?? null;
        const panel = tab(spec.id, spec.label);
        tabScroll.insertBefore(ribTabsById.get(spec.id)!.btn, ref);
        void panel;
      },
      removeTab: (id) => {
        const node = ribTabsById.get(id);
        if (!node) return warn("tab", id);
        node.btn.remove();
        node.panel.remove();
        ribTabsById.delete(id);
        tabButtons.delete(id);
        tabPanels.delete(id);
      },
      moveTab: (id, pos) => {
        const node = ribTabsById.get(id);
        if (!node) return warn("tab", id);
        const beforeId = anchorBeforeId(tabOrder(), pos, id);
        const ref = (beforeId ? ribTabsById.get(beforeId)?.btn : null) ?? null;
        tabScroll.insertBefore(node.btn, ref);
      },
      addGroup: (tabId, spec) => {
        const tabNode = ribTabsById.get(tabId);
        if (!tabNode) return warn("tab", tabId);
        if (ribGroupsById.has(spec.id)) return warn("group (already exists)", spec.id);
        const g = el("div", "rib-group");
        const c = el("div", "rib-controls");
        const l = el("div", "rib-label");
        l.textContent = spec.label;
        g.append(c, l);
        g.dataset["ribbonGroup"] = spec.id;
        ribGroupsById.set(spec.id, { tabId, groupEl: g, container: c });
        const beforeId = anchorBeforeId(groupOrder(tabId), spec, spec.id);
        const ref = beforeId ? ribGroupsById.get(beforeId)?.groupEl ?? null : null;
        tabNode.panel.insertBefore(g, ref);
      },
      removeGroup: (id) => {
        const node = ribGroupsById.get(id);
        if (!node) return warn("group", id);
        for (const itemId of itemOrder(id)) {
          const it = ribItemsById.get(itemId);
          if (it) dropSync(it.el as HTMLElement);
          ribItemsById.delete(itemId);
        }
        node.groupEl.remove();
        ribGroupsById.delete(id);
      },
      moveGroup: (id, pos) => {
        const node = ribGroupsById.get(id);
        if (!node) return warn("group", id);
        const beforeId = anchorBeforeId(groupOrder(node.tabId), pos, id);
        const ref = beforeId ? ribGroupsById.get(beforeId)?.groupEl ?? null : null;
        node.groupEl.parentElement?.insertBefore(node.groupEl, ref);
      },
      addButton: (groupId, spec) => {
        const gnode = ribGroupsById.get(groupId);
        if (!gnode) return warn("group", groupId);
        if (ribItemsById.has(spec.id)) return warn("button (id already exists)", spec.id);
        const b = buildCustomButton(spec);
        ribItemsById.set(spec.id, { groupId, el: b });
        const beforeId = anchorBeforeId(itemOrder(groupId), spec, spec.id);
        const ref = beforeId ? ribItemsById.get(beforeId)?.el ?? null : null;
        if (ref && ref.parentElement) ref.parentElement.insertBefore(b, ref);
        else gnode.container.appendChild(b);
      },
      removeItem: (id) => {
        const node = ribItemsById.get(id);
        if (!node) return warn("item", id);
        dropSync(node.el as HTMLElement);
        node.el.remove();
        ribItemsById.delete(id);
      },
      moveItem: (id, pos) => {
        const node = ribItemsById.get(id);
        if (!node) return warn("item", id);
        const targetGroup = pos.toGroup ?? node.groupId;
        const gnode = ribGroupsById.get(targetGroup);
        if (!gnode) return warn("group", targetGroup);
        const beforeId = anchorBeforeId(itemOrder(targetGroup), pos, id);
        const ref = beforeId ? ribItemsById.get(beforeId)?.el ?? null : null;
        if (ref && ref.parentElement) ref.parentElement.insertBefore(node.el, ref);
        else gnode.container.appendChild(node.el);
        node.groupId = targetGroup;
      },
    };
    try {
      runtime.customizeRibbon(api);
    } catch (err) {
      console.error("[canvas-word] customizeRibbon threw", err);
    }
    // Custom buttons' active/enabled predicates sync on the next syncToolbar()
    // (wired to editor onChange + the initial sync below).
  }

  // Fit-to-width zoom: the largest zoom (≤100%) at which the page fits the scroll
  // area's width. Only shrinks — a page that already fits stays at 100% (R2).
  const fitWidthZoom = (): number => {
    const pageW = editor.getDocument().section.pageWidthPx;
    const avail = app.clientWidth - 40; // small gutter + scrollbar allowance
    if (pageW <= 0 || avail <= 0) return editor.getZoom();
    return Math.max(0.3, Math.min(1, avail / pageW));
  };
  /** Somebody writes on a phone, where a page that fits is too small to read what one writes. */
  let isWritingClose = false;
  /** Chosen when they begin: with the text at the caret it would change under their hands. */
  let writingAt = 1;
  const READABLE_PX = 12;
  /** The text at the caret in a size that can be read, but never more than its real one. A heading doesn't make the text under it small. */
  const writingZoom = (): number => Math.max(fitWidthZoom(), Math.min(1, READABLE_PX / Math.min(16, editor.currentFormat().fontSizePx ?? 16)));
  const applyWriting = (isWriting: boolean): void => {
    if (isWriting === isWritingClose || (isWriting && (!autoFit || touchBarOptions.zoomsToWrite === false))) return;
    isWritingClose = isWriting;
    if (!autoFit) return; // somebody has zoomed meanwhile
    if (isWriting) writingAt = writingZoom();
    const z = isWriting ? writingAt : fitWidthZoom();
    if (Math.abs(z - editor.getZoom()) < 0.005) return;
    applyingFit = true;
    editor.zoomInPlace(z);
    applyingFit = false;
  };
  const applyFitWidth = (): void => {
    const before = editor.getZoom();
    const z = isWritingClose ? Math.max(writingAt, fitWidthZoom()) : fitWidthZoom();
    if (Math.abs(z - before) < 0.005) return;
    if (isWritingClose) {
      applyingFit = true;
      editor.zoomInPlace(z);
      applyingFit = false;
      return;
    }
    // Hold the top of the view, not its middle as a manual zoom does. Side panels that fold
    // away while the editor opens would otherwise scroll the first lines out of sight.
    const top = app.scrollTop;
    applyingFit = true;
    editor.setZoom(z);
    applyingFit = false;
    app.scrollTop = (top * editor.getZoom()) / before;
  };

  // Container-width-driven compact ribbon: when the EDITOR itself is narrow (not
  // just the viewport — so it also works embedded in a narrow pane on a wide page),
  // switch the body to a dense, single horizontally-scrollable row. Mirrors the
  // `.collapsed` class pattern. Hysteresis (enter <720, exit ≥760) avoids flapping.
  if (typeof ResizeObserver !== "undefined") {
    const COMPACT_ON = 720;
    const COMPACT_OFF = 760;
    // Below this the outline pane + a 100%-zoom page no longer fit side by side.
    const COLLAPSE_ON = 1000;
    const COLLAPSE_OFF = 1120;
    applyResponsive = (w: number): void => {
      // Compact ribbon (existing hysteresis).
      const on = toolbar.classList.contains("compact");
      if (!on && w < COMPACT_ON) toolbar.classList.add("compact");
      else if (on && w >= COMPACT_OFF) toolbar.classList.remove("compact");
      foldGroups();
      // Auto-collapse the outline when it and the page can't share the width
      // (R1/R4). Remembered, so it reopens once there's room — unless the user
      // toggled it manually in between (which clears the flag).
      if (w < COLLAPSE_ON && isOutlineOpen() && !autoCollapsedOutline) {
        autoCollapsedOutline = true;
        setOutlineOpen(false);
      } else if (w >= COLLAPSE_OFF && autoCollapsedOutline) {
        autoCollapsedOutline = false;
        setOutlineOpen(true);
      }
      // Keep the page fit-to-width while in auto-fit mode (R2).
      if (autoFit) applyFitWidth();
      // Tab-strip overflow indicator (R3).
      tabOverflowBtn.style.display = tabScroll.scrollWidth > tabScroll.clientWidth + 2 ? "" : "none";
    };
    compactRO = new ResizeObserver((entries) => {
      const apply = (): void => {
        for (const e of entries) applyResponsive(e.contentRect.width);
      };
      // An editor as tall as its document gets another height from it. In the same moment that is an error, which
      // the page is told of. Where a page is always fitted, it waits for the next frame.
      if (matchMedia("(pointer: coarse)").matches) requestAnimationFrame(() => teardown.signal.aborted || apply());
      else apply();
    });
    compactRO.observe(shell.root);
    // Initial fit-width: default the zoom to fit the page when the viewport can't
    // hold it at 100% and the embedder didn't pin a zoom (R2).
    // A tablet that is held sideways can be turned: then the page has to fit, though it does already.
    if (runtime.view?.zoom == null && (fitWidthZoom() < 1 || matchMedia("(pointer: coarse)").matches)) {
      autoFit = true;
      fitAgain = applyFitWidth;
      applyFitWidth();
    }
    applyResponsive(shell.root.getBoundingClientRect().width);
  }

  showTab("home");
  showFeatures();
  // After showTab (which re-pins), honor the embedder's initial collapsed choice.
  if (runtime.view?.ribbonCollapsed) setCollapsed(true);

  // ---- Command palette (Ctrl/Cmd+Shift+P, or Alt+Q as in Word) — every ribbon command reachable by name.
  // Gathers the live ribbon controls (enabled buttons only) plus any embedder
  // commands, so all ~145 actions are one keystroke away (critique Move 1).
  function openPalette(): void {
    withCommandPalette(({ showCommandPalette }) => {
      if (!teardown.signal.aborted) showCommandPalette(gatherPaletteCommands(), surfaces);
    });
  }
  const gatherPaletteCommands = (): PaletteCommand[] => {
    const out: PaletteCommand[] = [];
    const seen = new Set<string>();
    for (const [id, item] of ribItemsById) {
      const el = item.el;
      if (!(el instanceof HTMLButtonElement) || el.disabled || el.classList.contains("cw-off")) continue;
      if (!rights.history && el.classList.contains("cw-history-btn")) continue;
      const label = (el.title || el.textContent || "").trim();
      if (!label) continue;
      if (seen.has(label)) continue; // the same command often sits on two tabs
      seen.add(label);
      const tabId = ribGroupsById.get(item.groupId)?.tabId;
      const hint = (tabId ? ribTabsById.get(tabId)?.btn.textContent : "") ?? "";
      out.push({ id, label, hint, run: () => el.click() });
    }
    for (const [id, cmd] of commandRegistry) out.push({ id, label: cmd.label ?? id, hint: say("ribbon.command"), run: () => runRegisteredCommand(id) });
    out.sort((a, b) => a.label.localeCompare(b.label));
    return out;
  };
  window.addEventListener(
    "keydown",
    (e) => {
      const ctrl = e.ctrlKey || e.metaKey;
      const asked = (ctrl && e.shiftKey && !e.altKey && keyMatches("p", e)) || (e.altKey && !ctrl && !e.shiftKey && !isMac && keyMatches("q", e));
      if (e.defaultPrevented || !asked || !surfaces.ownsEvent(e)) return;
      e.preventDefault();
      openPalette();
    },
    { signal: teardown.signal },
  );

  // ---- Chrome preset: ribbon | minimal (Move 1 / FIX 2b) ------------------
  // `minimal` demotes the ribbon to a quiet ~44px command bar: hide the ribbon body,
  // tab strip and collapse chevron (identity/save, quick-access and Inspector/Review
  // clusters stay) and show a compact command cluster — style picker, the six core
  // formatting commands, an insert ＋ menu, and a ⋯ overflow that opens the palette.
  // Everything else reaches the user through the contextual bar, the Inspector and the
  // palette. The full ribbon is ALWAYS built (all command wiring, popovers, syncToolbar
  // state stay live) and so is this minibar — the preset is a pure show/hide skin swap.
  // That is exactly why it can be switched at RUNTIME (File ▸ Settings, FIX 2b) without
  // touching the editor core: caret/selection, undo history, open Navigator/Inspector
  // panels + their expanded sections, scroll and zoom all live outside the toolbar and
  // are left untouched — applyChrome only flips `display` on chrome elements.
  {
    const bar = el("div", "cw-minibar");

    const styleSel = document.createElement("select");
    styleSel.className = "cw-minibar-style";
    styleSel.title = say("ribbon.styleSelect");
    styleSel.setAttribute("aria-label", say("ribbon.style"));
    const fillStyleOptions = (): void => {
      const cur = styleSel.value;
      styleSel.textContent = "";
      for (const s of stylesheet().styles) {
        const o = document.createElement("option");
        o.value = s.id;
        o.textContent = styleTitle(s.name);
        styleSel.appendChild(o);
      }
      if (cur) styleSel.value = cur;
    };
    fillStyleOptions();
    styleSel.addEventListener("mousedown", () => fillStyleOptions()); // stay fresh after an import swaps the stylesheet
    styleSel.addEventListener("change", () => {
      const id = styleSel.value;
      const st = styleById(stylesheet(), id);
      editor.dispatch(st && styleType(st) === "character" ? applyCharStyle(id) : applyNamedStyle(id));
      editor.focus();
    });
    bar.appendChild(styleSel);
    bar.appendChild(el("span", "cw-minibar-sep"));

    const glyphBtn = (html: string, title: string, onClick: () => void): HTMLButtonElement => {
      const b = el("button", "cw-minibar-btn");
      b.innerHTML = html;
      b.title = title;
      b.setAttribute("aria-label", title);
      b.addEventListener("mousedown", (ev) => ev.preventDefault());
      b.addEventListener("click", () => { onClick(); editor.focus(); refreshMinimalBar(); });
      bar.appendChild(b);
      return b;
    };
    const bBold = glyphBtn(`<span style="font-weight:800">B</span>`, say("ribbon.boldKey"), () => editor.toggleStyle("bold"));
    const bItalic = glyphBtn(`<span style="font-style:italic;font-weight:600">I</span>`, say("ribbon.italicKey"), () => editor.toggleStyle("italic"));
    const bUnder = glyphBtn(`<span style="text-decoration:underline;font-weight:600">U</span>`, say("ribbon.underlineKey"), () => editor.toggleStyle("underline"));
    const bStrike = glyphBtn(`<span style="text-decoration:line-through;font-weight:600">S</span>`, say("ribbon.strikethrough"), () => editor.toggleStyle("strikethrough"));
    const bBullet = glyphBtn(ICONS.bullets, say("ribbon.bulletedList"), () => editor.dispatch(toggleList("bullet")));
    const bNumber = glyphBtn(ICONS.numbering, say("ribbon.numberedList"), () => editor.dispatch(toggleList("decimal")));
    bar.appendChild(el("span", "cw-minibar-sep"));

    const insertBtn = el("button", "cw-minibar-btn cw-minibar-insert");
    insertBtn.innerHTML = `<span style="font-size:17px;line-height:1">＋</span>`;
    insertBtn.title = say("common.insert");
    insertBtn.setAttribute("aria-label", say("common.insert"));
    insertBtn.addEventListener("mousedown", (ev) => ev.preventDefault());
    insertBtn.addEventListener("click", () => {
      const entries: MenuEntry[] = [
        { kind: "item", label: say("ribbon.table"), onClick: () => editor.dispatch(insertTable(3, 3)) },
        { kind: "item", label: say("ribbon.picture"), onClick: () => pickAndInsertImage() },
        { kind: "item", label: say("ribbon.pageBreak"), onClick: () => editor.dispatch(insertPageBreak()) },
        { kind: "item", label: say("ribbon.header"), onClick: () => editor.openHeaderFooter("header") },
        { kind: "item", label: say("ribbon.footer"), onClick: () => editor.openHeaderFooter("footer") },
        { kind: "submenu", label: say("ribbon.pageNumber"), items: pageNumberMenu(editor) },
        { kind: "item", label: say("ribbon.tableOfContents"), onClick: insertContents },
        { kind: "item", label: say("ribbon.footnote"), onClick: () => editor.dispatch(insertFootnoteCmd()) },
        { kind: "item", label: say("ribbon.citation2"), feature: "citations", onClick: () => editor.openCitation() },
        { kind: "item", label: say("ribbon.caption"), feature: "captions", onClick: () => editor.openCaptionDialog() },
        { kind: "item", label: say("ribbon.crossReference2"), feature: "captions", onClick: () => editor.openCrossReferenceDialog() },
        { kind: "sep" },
        { kind: "item", label: say("ribbon.moreCommands"), onClick: () => openPalette() },
      ];
      menuUnder(insertBtn, features.menu(entries));
    });
    bar.appendChild(insertBtn);

    const moreBtn = el("button", "cw-minibar-btn");
    moreBtn.innerHTML = `<span style="font-size:18px;line-height:1">⋯</span>`;
    moreBtn.title = say("ribbon.moreCommandsKey");
    moreBtn.setAttribute("aria-label", say("ribbon.moreCommands2"));
    moreBtn.addEventListener("mousedown", (ev) => ev.preventDefault());
    moreBtn.addEventListener("click", () => openPalette());
    bar.appendChild(moreBtn);

    identRow.insertBefore(bar, headerReview); // between quick-access and the mode controls

    refreshMinimalBar = (): void => {
      const f = editor.currentFormat();
      bBold.classList.toggle("on", f.bold);
      bItalic.classList.toggle("on", f.italic);
      bUnder.classList.toggle("on", f.underline);
      bStrike.classList.toggle("on", f.strikethrough);
      bBullet.classList.toggle("on", f.listKind === "bullet");
      bNumber.classList.toggle("on", f.listKind === "number");
      if (f.styleId && Array.from(styleSel.options).some((o) => o.value === f.styleId)) styleSel.value = f.styleId;
    };

    // Apply / swap the preset by show/hide only — nothing is rebuilt, so switching at
    // runtime preserves all editor state (caret, undo, panels, scroll, zoom, dirty).
    const CHROME_PREF_KEY = "cw:pref:chrome";
    let currentChrome: ChromePreset = config.chrome;
    const applyChrome = (preset: ChromePreset): void => {
      const minimal = preset === "minimal";
      toolbar.classList.toggle("cw-chrome-minimal", minimal);
      // "" (not a fixed value) so the ribbon's `.collapsed` rule still governs the body.
      bodies.style.display = minimal ? "none" : "";
      tabScroll.style.display = minimal ? "none" : "";
      collapseBtn.style.display = minimal ? "none" : "";
      tabsBar.style.display = minimal ? "none" : ""; // row 2 (tabs) is empty in minimal
      bar.style.display = minimal ? "" : "none";
      if (minimal) { tabOverflowBtn.style.display = "none"; refreshMinimalBar(); }
      currentChrome = preset;
      // Recompute width-driven state (tab-overflow indicator, compact) for the new layout.
      applyResponsive(shell.root.getBoundingClientRect().width);
    };
    getChromePref = (): ChromePreset => currentChrome;
    const chromePaneOn = config.settings.enabled && config.settings.chrome;
    setChromePref = (preset: ChromePreset): void => {
      if (preset === currentChrome) return;
      applyChrome(preset);
      if (chromePaneOn) writePref(CHROME_PREF_KEY, preset);
      editor.focus();
    };
    // Initial preset: a persisted user choice (when the Chrome pane is available)
    // overrides the embedder's `chrome` default; a hidden pane hands control back to it.
    const persistedChrome = chromePaneOn ? readPref(CHROME_PREF_KEY, ["ribbon", "minimal"] as const) : null;
    applyChrome(persistedChrome ?? config.chrome);
  }

  // ---- phones and tablets ---------------------------------------------------
  if (hasTouchBar) {
    void import("./ui/touchBar").then(({ createTouchBar, setSeen }) => {
      if (teardown.signal.aborted) return;
      let wasSeen = { ...seenOfWindow(), zero: zeroOfFixed() };
      /** What is written in a panel at the side, such as a reply, comes between the bars and the keyboard with its button, until somebody scrolls. */
      const showPaneField = (seen: { top: number; bottom: number }, was: { top: number; bottom: number }): void => {
        const field = (shell.root.getRootNode() as Node & DocumentOrShadowRoot).activeElement;
        if (!field?.matches("input, textarea") || !field.closest(".cw-review, .cw-inspector")) return;
        const r = field.getBoundingClientRect();
        const isKeyboard = Math.abs(seen.bottom - seen.top - (was.bottom - was.top)) > 1;
        if (isKeyboard && r.bottom > was.top && r.top < was.bottom) followsPaneField = true;
        if (followsPaneField) intoPane(field);
      };
      for (const by of ["touchstart", "wheel"]) window.addEventListener(by, () => void (followsPaneField = false), { capture: true, passive: true, signal: teardown.signal });
      shell.workarea.addEventListener("focusin", () => void (followsPaneField = true), { signal: teardown.signal });
      const placeOthers = (): void => {
        placeFind();
        // Zoomed in with two fingers, what is seen is a part of the page that moves about.
        if (!touchBar || teardown.signal.aborted || (window.visualViewport?.scale ?? 1) > 1.01) return;
        const seen = { ...seenOfWindow(), zero: zeroOfFixed() };
        // Over the lower bar, if that is where the keyboard or the window ends. An editor in a long page can be anywhere.
        const { bottom } = touchBar.room();
        raiseNotices(teardown.signal, endOfFixed() - (bottom < seen.bottom && seen.bottom - bottom < 150 ? bottom : seen.bottom));
        setSeen(seen.top - seen.zero, seen.bottom - seen.top);
        // The keyboard has come or gone, or an iPhone has moved the page. Otherwise a dialog stays where somebody has put it.
        const isOther = (["top", "bottom", "zero"] as const).some((k) => Math.abs(seen[k] - wasSeen[k]) > 1);
        const was = wasSeen;
        wasSeen = seen;
        if (isOther) for (const e of document.querySelectorAll<HTMLElement>(".cw-pop, .cw-floating")) {
          const r = e.getBoundingClientRect();
          if (r.bottom <= seen.bottom && r.top >= seen.top) continue;
          if (e === activePop) e.style.maxHeight = `${seen.bottom - seen.top - 12}px`;
          e.style.top = `${Math.max(seen.top + 6, Math.min(r.top, seen.bottom - e.offsetHeight - 6)) - zeroOf(e).top}px`;
        }
        if (isOther) showPaneField(seen, was);
      };
      touchBar = createTouchBar({
        root: shell.root, workarea: shell.workarea, app, statusbar: shell.statusbar, bodies, identity: docIdent, modes: modeSel, undo: undoQat, redo: redoQat, save: saveQat, review: reviewBtn,
        role: () => (access === "none" ? access : readonly ? "read" : access),
        isViewing: () => editor.getMode() === "view",
        isEmpty: () => {
          const { blocks } = editor.getDocument();
          return blocks.length === 1 && blocks[0]!.kind === "paragraph" && blocks[0]!.runs.every((r) => !r.text);
        },
        tabs: () => [...tabScroll.querySelectorAll<HTMLElement>(".rib-tab")].filter((b) => getComputedStyle(b).display !== "none").map((b) => ({ id: b.dataset["ribbonTab"]!, label: b.textContent ?? "", isPassing: b.classList.contains("rib-tab-ctx") })),
        showTab,
        tabOf: (id) => ribGroupsById.get(ribItemsById.get(id)?.groupId ?? "")?.tabId,
        item: (id) => {
          const item = ribItemsById.get(id);
          return item && !item.el.closest(".cw-off") ? item.el : null;
        },
        items: () => [...ribItemsById].flatMap(([id, { el, groupId }]) => {
          const group = ribGroupsById.get(groupId);
          return !group || getComputedStyle(group.groupEl).display === "none" || (!rights.history && el.classList.contains("cw-history-btn")) ? [] : [{ id, el, tab: group.tabId }];
        }),
        commands: () => [...commandRegistry].map(([id, cmd]) => ({ label: cmd.label ?? id, run: () => runRegisteredCommand(id) })),
        styles: () => {
          const now = editor.currentFormat().styleId;
          return stylesheet().styles.map((s) => ({
            name: styleTitle(s.name),
            isCurrent: s.id === now,
            apply: () => {
              editor.dispatch(styleType(s) === "character" ? applyCharStyle(s.id) : applyNamedStyle(s.id));
              editor.focus();
            },
          }));
        },
        others: [{ label: say("ribbon.inspector"), el: inspectorBtn }],
        pinned: touchBarOptions.pinned,
        forReaders: (touchBarOptions.forReaders ?? []).map((b) => ({ label: b.label ?? b.tooltip ?? b.id, icon: b.icon, run: () => runCustomButton(b) })),
        find: () => openFind(),
        toggleReview: () => toggleReview(),
        toggleNavigator: () => setOutlineOpen(!isOutlineOpen()),
        openMenu: menuUnder,
        focus: () => editor.focus(),
        onWriting: applyWriting,
        setKeyboard: (isWanted) => editor.setKeyboard(isWanted),
        keepCaretSeen: (change) => editor.keepCaretSeen(change),
        onPlaced: () => placeOthers(),
        closeFind: () => closeFind(),
        startsWriting: touchBarOptions.opens === "writing",
        signal: teardown.signal,
      });
      placeOthers();
      applyResponsive(shell.root.getBoundingClientRect().width);
    }).catch((e: unknown) => {
      // Without a connection, for example. Then the ribbon is there, and a tap calls the keyboard up.
      console.warn("[canvas-word] the bar for fingers couldn't be loaded", e);
      if (teardown.signal.aborted) return;
      isRibbonBack = true;
      shell.root.classList.remove("cw-touched");
      editor.setKeyboard(true);
    });
  }

  // ---- toolbar controls mirror the caret formatting -----------------------
  let lastStylesheet = editor.getDocument().stylesheet ?? null;
  let lastUsedSig = ""; // signature of the in-use style set (for the gallery filter)
  syncToolbar = (): void => {
    syncCiteStyle();
    // A .docx import swaps the whole stylesheet — rebuild the gallery so
    // imported style ids (Heading 1, …) resolve instead of sticking on Normal.
    const sheet = editor.getDocument().stylesheet ?? null;
    if (sheet !== lastStylesheet || galleryEditor !== editor) {
      lastStylesheet = sheet;
      rebuildStyleGallery();
      styleMgr?.refresh();
    } else if (hideUnusedStyles) {
      // While the "in use" filter is on, keep it live as usage changes (applying
      // or clearing a style). Cheap signature check — only runs while filtering.
      const sig = [...usedStyleIds()].sort().join(",");
      if (sig !== lastUsedSig) { lastUsedSig = sig; rebuildStyleGallery(); }
    }
    const f = editor.currentFormat();
    if (f.styleId) {
      // Paragraph references a style the gallery doesn't list (importer kept the
      // ref but the sheet lacks it) — surface it rather than lying.
      if (!styleCards.has(f.styleId)) addStyleCard(f.styleId, f.styleId);
      for (const [id, c] of styleCards) c.classList.toggle("active", id === f.styleId);
    }
    if (f.fontFamily) {
      const inList = (): HTMLOptionElement | undefined => Array.from(fontSelect.options).find((o) => o.value.toLowerCase() === f.fontFamily!.toLowerCase());
      // The text can have a font that we don't, and is drawn in another. Its name is still the right answer.
      if (!inList()) opt(fontSelect, f.fontFamily, firstFamilyToken(f.fontFamily));
      fontSelect.value = inList()!.value;
    }
    if (f.fontSizePx !== null && document.activeElement !== sizeInput) {
      sizeInput.value = String(pxToPt(f.fontSizePx));
    }
    curLineHeight = f.lineHeight; // read by the line-spacing menu when opened
    // Pressed state for B/I/U/S, highlight, sub/super, lists, alignment.
    for (const t of toggleButtons) t.el.classList.toggle("active", t.active(f));
    // Enabled state for context-dependent buttons (image, content control, …).
    for (const e of enableButtons) {
      const on = e.enabled(f);
      e.el.disabled = !on;
      const t = on || !e.hint ? e.title : `${e.title} — ${e.hint}`;
      e.el.title = t;
      e.el.setAttribute("aria-label", t); // keep the accessible name in step with the tooltip
    }
    for (const item of ribItemsById.values()) if (item.stays) item.el.classList.toggle("cw-off", isLeftOut(item));
    queueMicrotask(() => touchBar?.sync()); // after all of this
    syncQat(); // grey the quick-access undo/redo to match the stack
    // Reveal/hide contextual tabs by selection; if the active tab just hid, fall
    // back to Home so the user is never stranded on an invisible tab.
    for (const ct of contextualTabs) {
      const show = ct.pred(f);
      ct.btn.style.display = show ? "" : "none";
      if (!show && ct.btn.classList.contains("active")) showTab("home");
    }
  };

  // Reflect the live zoom (also driven by Ctrl+wheel): snap the select to the
  // nearest preset, or insert a one-off "NN%" option for in-between values.
  syncZoom = (z: number): void => {
    const pct = `${Math.round(z * 100)}%`;
    const preset = [...zoomSel.options].find((o) => o.textContent === pct);
    [...zoomSel.options].filter((o) => o.dataset["custom"]).forEach((o) => o.remove());
    if (preset) {
      zoomSel.value = preset.value;
    } else {
      const o = el("option");
      o.value = String(z);
      o.textContent = pct;
      o.dataset["custom"] = "1";
      zoomSel.appendChild(o);
      zoomSel.value = String(z);
    }
  };

  syncToolbar(); // set initial pressed/enabled state before the first edit
}

// ---- status bar (page count, word/character count, zoom slider) -------------
{
  const sb = shell.statusbar;
  if (runtime.view?.statusBar === false) sb.style.display = "none";
  if (sb) {
    const left = document.createElement("div");
    left.className = "sb-left";
    const right = document.createElement("div");
    right.className = "sb-right";
    sb.append(left, right);
    const item = (parent: HTMLElement): HTMLSpanElement => {
      const s = document.createElement("span");
      s.className = "sb-item";
      parent.appendChild(s);
      return s;
    };
    const pageItem = item(left);
    const wordItem = document.createElement("button");
    wordItem.type = "button";
    wordItem.className = "sb-item sb-words";
    wordItem.title = say("ribbon.wordCount");
    wordItem.addEventListener("click", () => openWordCount());
    left.append(wordItem);

    const zBtn = (label: string, title: string, does: string, onClick: () => void): void => {
      const b = document.createElement("button");
      b.className = `sb-btn ${does}`;
      b.textContent = label;
      b.title = title;
      b.addEventListener("click", onClick);
      right.appendChild(b);
    };
    zBtn("−", say("ribbon.zoomOut"), "sb-zoom-out", () => editor.setZoom(editor.getZoom() / config.behavior.zoomStep));
    const slider = document.createElement("input");
    slider.type = "range";
    slider.min = "50";
    slider.max = "300";
    slider.step = "10";
    slider.title = say("ribbon.zoom");
    slider.addEventListener("input", () => editor.setZoom(Number(slider.value) / 100));
    right.appendChild(slider);
    zBtn("+", say("ribbon.zoomIn"), "sb-zoom-in", () => editor.setZoom(editor.getZoom() * config.behavior.zoomStep));
    const zLabel = document.createElement("span");
    zLabel.className = "sb-item sb-zoom";
    right.appendChild(zLabel);

    // Page shown is the one the user is LOOKING AT (scroll), not where the caret
    // is: the deepest page whose top has scrolled above a line in the upper view.
    let pageCount = 1;
    const setPageItem = (): void => {
      const phs = app.querySelectorAll<HTMLElement>("[data-page]");
      let current = 1;
      if (phs.length) {
        const appRect = app.getBoundingClientRect();
        const refLine = appRect.top + appRect.height * 0.3;
        // The pages are below one another, so halving finds it without measuring each.
        let [above, below] = [0, phs.length];
        while (below - above > 1) {
          const mid = (above + below) >> 1;
          if (phs[mid]!.getBoundingClientRect().top <= refLine) above = mid;
          else below = mid;
        }
        current = Number(phs[above]!.dataset["page"]) + 1;
      }
      pageItem.textContent = say("status.pageOf", { page: Math.min(current, pageCount), pages: pageCount });
    };

    // What to count is this person's choice, for every document.
    const COUNTED = { notes: false, headersFooters: false, tables: true, captions: true, bibliography: true };
    let countOptions: CountOptions = Object.fromEntries(
      Object.entries(COUNTED).map(([part, byDefault]) => {
        const chosen = readPref(`cw:pref:count.${part}`, ["yes", "no"]);
        return [part, chosen === null ? byDefault : chosen === "yes"];
      }),
    );
    let countDialog: { refresh(): void; close(): void } | null = null;
    let countTimer: ReturnType<typeof setTimeout> | undefined;
    let total = 0;

    const selectedCounts = (): TextCounts | null => {
      const ranges = editor.getSelectedRanges().filter((r) => r.end > r.start);
      if (ranges.length === 0) return null;
      const sum: TextCounts = { words: 0, chars: 0, charsNoSpaces: 0, paragraphs: 0 };
      const struck = struckText(editor.getReview());
      const { doc: shown, ranges: differ } = resolveReferences(editor.getDocument(), struck);
      for (const range of ranges) {
        const para = blockById(shown, range.para.id) ?? range.para;
        const [start, end] = [toShownOffset(differ.get(para.id), range.start), toShownOffset(differ.get(para.id), range.end)];
        const whole = start === 0 && end >= textOfRuns(para.runs).length;
        const gone = struck?.has(para.id) ? struckIn(editor.getReview(), para.id).map((s) => ({ start: toShownOffset(differ.get(para.id), s.start), end: toShownOffset(differ.get(para.id), s.end) })) : [];
        const n = whole && gone.length === 0 ? countParagraph(para) : countRuns(unstruck({ start, end }, gone).flatMap((r) => sliceRuns(para.runs, r.start, r.end)));
        for (const k of ["words", "chars", "charsNoSpaces", "paragraphs"] as const) sum[k] += n[k];
      }
      return sum;
    };
    const showWords = (): void => {
            const goal = editor.getDocument().wordGoal;
      const selected = selectedCounts();
      wordItem.textContent = selected ? say("status.wordsSelected", { n: total, selected: formatNumber(selected.words), count: formatNumber(total) })
        : goal ? say("status.wordsOfGoal", { count: formatNumber(total), goal: formatNumber(goal) })
        : say("status.words", { n: total, count: formatNumber(total) });
      if (goal) {
        const line = document.createElement("span");
        line.className = "sb-goal";
        const done = document.createElement("i");
        done.style.width = `${Math.min(100, (total / goal) * 100)}%`;
        line.append(done);
        wordItem.append(line);
      }
      wordItem.title = goal ? say("status.goalTip", { percent: Math.floor((total / goal) * 100), goal: formatNumber(goal) }) : say("ribbon.wordCount");
      // Lines and pages take a layout: not at every key.
      clearTimeout(countTimer);
      if (countDialog) countTimer = setTimeout(() => countDialog?.refresh(), 300);
    };
    // A drag over text moves the selection many times in a frame.
    let selectedFrame = 0;
    refreshSelectedWords = (): void => {
      selectedFrame ||= requestAnimationFrame(() => {
        selectedFrame = 0;
        if (!teardown.signal.aborted) showWords();
      });
    };
    let countOpening = false;
    openWordCount = (): void => {
      if (countDialog) return countDialog.close();
      if (countOpening) return;
      countOpening = true;
      void import("./ui/wordCount").then(({ showWordCount, countLines }) => {
        countOpening = false;
        if (teardown.signal.aborted) return;
        // An older server doesn't know the operation that sets a goal.
        const maySetGoal = !readonly && editor.getMode() !== "view" && (!sync || sync.serverProtocol >= 2);
        countDialog = showWordCount({
          surfaces,
          counts: () => {
            const [d, tree] = [editor.getDocument(), editor.getDocumentPages()];
            const selected = selectedCounts();
            return {
              document: { ...countDocument(d, countOptions, struckText(editor.getReview())), ...countLines(tree, d, countOptions) },
              selection: selected && { ...selected, ...countLines(tree, d, countOptions, editor.getSelectedRanges()) },
            };
          },
          parts: countableParts(editor.getDocument()),
          options: countOptions,
          onOptions: (next) => {
            countOptions = next;
            for (const [part, on] of Object.entries(next)) writePref(`cw:pref:count.${part}`, on ? "yes" : "no");
            refreshStatus();
          },
          goal: () => editor.getDocument().wordGoal,
          setGoal: maySetGoal ? (words) => editor.dispatch(setWordGoal(words)) : undefined,
          onClose: () => {
            countDialog = null;
            editor.focus();
          },
        });
      });
    };
    refreshStatus = (): void => {
      pageCount = editor.getLayoutInfo().pageCount;
      total = countDocument(editor.getDocument(), countOptions, struckText(editor.getReview())).words;
      showWords();
      const pct = Math.round(editor.getZoom() * 100);
      slider.value = String(Math.min(300, Math.max(50, pct)));
      zLabel.textContent = `${pct}%`;
      setPageItem();
    };
    // Scrolling only re-evaluates the visible page (cheap) — not the word count.
    app.addEventListener("scroll", setPageItem, { passive: true });
    window.addEventListener("resize", setPageItem, { signal: teardown.signal });
    refreshStatus();
  }
}

// ---- horizontal ruler (inch ticks, margin shading, draggable indents) -------
{
  // View-only: the ruler's only interactions are draggable indent markers, so
  // hide it (refreshRuler also early-returns while hidden).
  const rulerRow = shell.ruler.parentElement as HTMLElement; // .cw-ruler-row
  const rulerCorner = rulerRow.firstElementChild as HTMLElement; // .cw-ruler-corner (spacer over the vruler)
  const ruler = readonly ? null : shell.ruler;
  // Apply initial visibility: hide the whole ruler-row when the horizontal ruler
  // is off (otherwise it leaves an empty 22px bar), and hide the corner spacer
  // when the vertical ruler is off so the horizontal ruler aligns with .cw-app.
  if (!showHRuler) {
    rulerRow.classList.add("hidden");
    shell.ruler.classList.add("hidden");
  }
  if (!showVRuler) {
    shell.vruler.classList.add("hidden");
    rulerCorner.classList.add("hidden");
  }
  if (ruler) {
    const canvas = document.createElement("canvas");
    const leftMarker = document.createElement("div");
    leftMarker.className = "ruler-marker ruler-left";
    leftMarker.title = say("status.leftIndentDragToSet");
    const firstMarker = document.createElement("div");
    firstMarker.className = "ruler-marker ruler-first";
    firstMarker.title = say("status.firstLineIndentDragToSet");
    ruler.append(canvas, leftMarker, firstMarker);

    // Geometry captured each refresh, read by the drag handlers.
    let geom: { contentLeft: number; zoom: number; paraId: string | null; li: number; fi: number } | null = null;

    const draw = (W: number, H: number, pageLeft: number, pageW: number, columns: { left: number; right: number }[], zoom: number): void => {
      const ctx = canvas.getContext("2d");
      if (!ctx) return;
      const dpr = window.devicePixelRatio || 1;
      canvas.width = Math.round(W * dpr);
      canvas.height = Math.round(H * dpr);
      canvas.style.width = `${W}px`;
      canvas.style.height = `${H}px`;
      ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
      ctx.clearRect(0, 0, W, H);
      // page band (margins greyed, content white)
      ctx.fillStyle = config.theme.ruler.bg;
      ctx.fillRect(pageLeft, 4, pageW, H - 8);
      ctx.fillStyle = config.theme.ruler.content;
      for (const c of columns) ctx.fillRect(c.left, 4, c.right - c.left, H - 8);
      // inch ticks + numbers, measured from the left edge of each column (Word's 0)
      // Ticks hang from the top of the ruler band; numbers sit in the lower half
      // so they never overlap the tick lines.
      const inch = unitToPx(1, lengthUnit()) * zoom;
      const tickTop = RULER_TICK_START; // top of the page band
      const tickBot = RULER_TICK_LEN;   // bottom of the major tick (6 px, upper half only)
      const halfTickBot = RULER_HALF_TICK_LEN; // bottom of the half-inch tick (4 px)
      const numY = H - 4;       // number baseline anchored to the bottom of the band
      ctx.strokeStyle = config.theme.ruler.line;
      ctx.fillStyle = config.theme.ruler.label;
      ctx.font = config.theme.ruler.font;
      ctx.textAlign = "center";
      ctx.textBaseline = "bottom";
      ctx.lineWidth = 1;
      for (const { left, right } of columns) for (let i = 1; left + i * inch < right - 2; i++) {
        const x = Math.round(left + i * inch) + 0.5;
        ctx.beginPath();
        ctx.moveTo(x, tickTop);
        ctx.lineTo(x, tickBot);
        ctx.stroke();
        ctx.fillText(String(i), x, numY);
        // mid tick at the half-inch
        const hx = Math.round(left + (i - 0.5) * inch) + 0.5;
        ctx.beginPath();
        ctx.moveTo(hx, tickTop);
        ctx.lineTo(hx, halfTickBot);
        ctx.stroke();
      }
    };

    refreshRuler = (): void => {
      if (ruler.classList.contains("hidden")) return;
      const tree = editor.getLayoutTree();
      const sel = editor.getSelection();
      const at = sel && caretRect(tree, sel.focus);
      const page = tree.pages[at?.pageIndex ?? 0];
      const ph = page && app.querySelector<HTMLElement>(`[data-page="${page.index}"]`);
      if (!ph) {
        leftMarker.style.display = firstMarker.style.display = "none";
        return;
      }
      const appRect = app.getBoundingClientRect();
      const phRect = ph.getBoundingClientRect();
      const zoom = editor.getZoom();
      const pageLeft = phRect.left - appRect.left;
      const pageW = phRect.width;
      const here = at && columnAt(tree, at.pageIndex, at.x + 1, at.y + 1);
      const boxes = here?.region.columns ?? page.regions?.[0]?.columns ?? [{ x: page.marginPx.left, width: page.widthPx - page.marginPx.left - page.marginPx.right }];
      const columns = boxes.map((b) => ({ left: pageLeft + b.x * zoom, right: pageLeft + (b.x + b.width) * zoom }));
      const cL = columns[here?.column ?? 0]!.left;
      draw(ruler.clientWidth, ruler.clientHeight, pageLeft, pageW, columns, zoom);
      // indent markers for the caret paragraph
      const para = sel ? paragraphsOf(editor.getDocument()).find((p) => p.id === sel.focus.blockId) : null;
      if (para) {
        const li = para.style.indentLeftPx ?? 0;
        const fi = para.style.indentFirstLinePx ?? 0;
        leftMarker.style.left = `${cL + li * zoom - 5}px`;
        firstMarker.style.left = `${cL + (li + fi) * zoom - 5}px`;
        leftMarker.style.display = firstMarker.style.display = "block";
        geom = { contentLeft: cL, zoom, paraId: para.id, li, fi };
      } else {
        leftMarker.style.display = firstMarker.style.display = "none";
        geom = null;
      }
    };

    const startDrag = (which: "left" | "first") => (e: PointerEvent): void => {
      const g = geom;
      if (!g || !g.paraId) return;
      e.preventDefault();
      let liNext = g.li;
      let fiNext = g.fi;
      const onMove = (ev: PointerEvent): void => {
        const x = ev.clientX - app.getBoundingClientRect().left;
        const px = Math.max(0, (x - g.contentLeft) / g.zoom);
        if (which === "left") {
          liNext = px;
          leftMarker.style.left = `${g.contentLeft + liNext * g.zoom - 5}px`;
          firstMarker.style.left = `${g.contentLeft + (liNext + fiNext) * g.zoom - 5}px`;
        } else {
          fiNext = px - liNext; // first line sits at left-indent + first-line-indent
          firstMarker.style.left = `${g.contentLeft + px * g.zoom - 5}px`;
        }
      };
      const onUp = (): void => {
        window.removeEventListener("pointermove", onMove);
        window.removeEventListener("pointerup", onUp);
        editor.dispatch(
          setParaProps(which === "left" ? { indentLeftPx: Math.round(liNext) } : { indentFirstLinePx: Math.round(fiNext) }),
        );
        editor.focus();
      };
      window.addEventListener("pointermove", onMove);
      window.addEventListener("pointerup", onUp);
    };
    leftMarker.addEventListener("pointerdown", startDrag("left"));
    firstMarker.addEventListener("pointerdown", startDrag("first"));

    app.addEventListener("scroll", () => refreshRuler());
    window.addEventListener("resize", () => refreshRuler(), { signal: teardown.signal });
    // expose a toggle for the View-tab button — toggles the whole ruler-row (so
    // the corner spacer doesn't linger as an empty bar) and the ruler in lockstep.
    toggleRuler = (): boolean => {
      const hidden = rulerRow.classList.toggle("hidden");
      ruler.classList.toggle("hidden", hidden);
      if (!hidden) refreshRuler();
      return !hidden;
    };
    refreshRuler();
  }

  // ---- vertical ruler (inch ticks + draggable top/bottom margin markers) ----
  // A mirror of the horizontal ruler down the left of the scroll area, with
  // draggable handles at the page's top/bottom margin boundaries (Word's vertical
  // ruler resize). Tracks the topmost visible page so it stays meaningful while
  // scrolling.
  if (!readonly) {
    const vruler = shell.vruler;
    const vcanvas = document.createElement("canvas");
    const topMarker = document.createElement("div");
    topMarker.className = "vruler-marker vruler-top";
    topMarker.title = say("status.topMarginDragToSet");
    const bottomMarker = document.createElement("div");
    bottomMarker.className = "vruler-marker vruler-bottom";
    bottomMarker.title = say("status.bottomMarginDragToSet");
    vruler.append(vcanvas, topMarker, bottomMarker);

    // Geometry captured each refresh, read by the margin drag handlers.
    let vgeom: { pageTop: number; pageH: number; zoom: number; topPx: number; bottomPx: number } | null = null;

    const drawV = (W: number, H: number, pageTop: number, pageH: number, cT: number, cB: number, zoom: number): void => {
      const ctx = vcanvas.getContext("2d");
      if (!ctx) return;
      const dpr = Math.min(window.devicePixelRatio || 1, 16384 / Math.max(1, H)); // as long as the document where the host scrolls
      vcanvas.width = Math.round(W * dpr);
      vcanvas.height = Math.round(H * dpr);
      vcanvas.style.width = `${W}px`;
      vcanvas.style.height = `${H}px`;
      ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
      ctx.clearRect(0, 0, W, H);
      // page band (margins greyed, content white) — mirror of the horizontal draw
      ctx.fillStyle = config.theme.ruler.bg;
      ctx.fillRect(4, pageTop, W - 8, pageH);
      ctx.fillStyle = config.theme.ruler.content;
      ctx.fillRect(4, cT, W - 8, cB - cT);
      // inch ticks + numbers, measured from the top content edge (Word's 0)
      const inch = unitToPx(1, lengthUnit()) * zoom;
      const tickLeft = RULER_TICK_START;
      const tickRight = RULER_TICK_LEN; // major tick (6 px)
      const halfTickRight = RULER_HALF_TICK_LEN; // half-inch tick (4 px)
      const numX = W - 4;
      ctx.strokeStyle = config.theme.ruler.line;
      ctx.fillStyle = config.theme.ruler.label;
      ctx.font = config.theme.ruler.font;
      ctx.textAlign = "right";
      ctx.textBaseline = "middle";
      ctx.lineWidth = 1;
      for (let i = 1; cT + i * inch < cB - 2; i++) {
        const y = Math.round(cT + i * inch) + 0.5;
        ctx.beginPath();
        ctx.moveTo(tickLeft, y);
        ctx.lineTo(tickRight, y);
        ctx.stroke();
        ctx.fillText(String(i), numX, y);
        const hy = Math.round(cT + (i - 0.5) * inch) + 0.5;
        ctx.beginPath();
        ctx.moveTo(tickLeft, hy);
        ctx.lineTo(halfTickRight, hy);
        ctx.stroke();
      }
    };

    refreshVRuler = (): void => {
      if (vruler.classList.contains("hidden")) return;
      const appRect = app.getBoundingClientRect();
      // Topmost page still in view (its bottom past the scroll area's top), so the
      // ruler tracks the page you're reading rather than always page 1.
      let ph: HTMLElement | null = null;
      for (const el of app.querySelectorAll<HTMLElement>("[data-page]")) {
        if (el.getBoundingClientRect().bottom > appRect.top) {
          ph = el;
          break;
        }
      }
      if (!ph) {
        topMarker.style.display = bottomMarker.style.display = "none";
        vgeom = null;
        return;
      }
      const vRect = vruler.getBoundingClientRect();
      const phRect = ph.getBoundingClientRect();
      const zoom = editor.getZoom();
      const { marginPx } = editor.getLayoutTree().pages[Number(ph.dataset["page"])] ?? editor.getDocument().section;
      const pageTop = phRect.top - vRect.top;
      const pageH = phRect.height;
      const cT = pageTop + marginPx.top * zoom;
      const cB = pageTop + pageH - marginPx.bottom * zoom;
      drawV(vruler.clientWidth, vruler.clientHeight, pageTop, pageH, cT, cB, zoom);
      // Position the margin handles at the content boundaries (centered on them).
      topMarker.style.top = `${cT - 5}px`;
      bottomMarker.style.top = `${cB - 5}px`;
      topMarker.style.display = bottomMarker.style.display = "block";
      vgeom = { pageTop, pageH, zoom, topPx: marginPx.top, bottomPx: marginPx.bottom };
    };

    const startVDrag = (which: "top" | "bottom") => (e: PointerEvent): void => {
      const g = vgeom;
      if (!g) return;
      e.preventDefault();
      let topNext = g.topPx;
      let bottomNext = g.bottomPx;
      const pageHDoc = g.pageH / g.zoom; // page height in document px
      const MIN_CONTENT = 48; // keep at least this much white between margins
      const onMove = (ev: PointerEvent): void => {
        const y = ev.clientY - vruler.getBoundingClientRect().top; // ruler-local screen-y
        if (which === "top") {
          const maxTop = pageHDoc - bottomNext - MIN_CONTENT;
          topNext = Math.max(0, Math.min(maxTop, (y - g.pageTop) / g.zoom));
          topMarker.style.top = `${g.pageTop + topNext * g.zoom - 5}px`;
        } else {
          const pageBottom = g.pageTop + g.pageH;
          const maxBottom = pageHDoc - topNext - MIN_CONTENT;
          bottomNext = Math.max(0, Math.min(maxBottom, (pageBottom - y) / g.zoom));
          bottomMarker.style.top = `${pageBottom - bottomNext * g.zoom - 5}px`;
        }
      };
      const onUp = (): void => {
        window.removeEventListener("pointermove", onMove);
        window.removeEventListener("pointerup", onUp);
        const base = pageSetupAt({ doc: editor.getDocument(), selection: editor.getSelection() });
        editor.dispatch(
          applyPageSetup({
            ...base,
            marginPx: { ...base.marginPx, top: Math.round(topNext), bottom: Math.round(bottomNext) },
          }),
        );
        editor.focus();
      };
      window.addEventListener("pointermove", onMove);
      window.addEventListener("pointerup", onUp);
    };
    topMarker.addEventListener("pointerdown", startVDrag("top"));
    bottomMarker.addEventListener("pointerdown", startVDrag("bottom"));

    app.addEventListener("scroll", () => refreshVRuler());
    window.addEventListener("resize", () => refreshVRuler(), { signal: teardown.signal });
    toggleVRuler = (): boolean => {
      const hidden = vruler.classList.toggle("hidden");
      rulerCorner.classList.toggle("hidden", hidden); // corner spacer tracks the vruler
      refreshRuler(); // the horizontal ruler shifts as the corner appears/disappears
      if (!hidden) refreshVRuler();
      return !hidden;
    };
    refreshVRuler();
  }
}

// ---- contextual floating toolbars ------------------------------------------
// One priority-based manager shows the single most-relevant floating bar above the
// caret/selection: the selected-image bar, the hyperlink bar, the text format bar,
// and any embedder-registered `contextToolbars`. Edit-only (view mode has nothing
// to format). The manager owns the scroll/resize/Escape lifecycle and the mutual
// exclusion (highest priority wins) that used to be hand-wired per bar.
if (!readonly) {
  const isRangeSelection = (): boolean => {
    const sel = editor.getSelection();
    if (!sel) return false;
    return sel.anchor.blockId !== sel.focus.blockId || sel.anchor.offset !== sel.focus.offset;
  };
  const clampSizePx = (pt: number): number => Math.min(96, Math.max(6, sharedPtToPx(pt)));

  const FORMATTING = new Set(["image", "shape", "table", "equation", "list", "toc", "text-format", "insert-menu"]);
  // On a phone the panels lie over the pages, and nothing of the pages belongs over them.
  const panels = [shell.review, shell.inspector, shell.outline];
  const isCovered = (): boolean => !!touchBar && touchLayoutOf(shell.root) !== "tablet" && panels.some((p) => p.classList.contains("open"));
  const manager = createContextToolbarManager({
    scrollEl: app,
    signal: teardown.signal,
    room: () => touchBar?.room() ?? null,
    // A finger gets a menu at the text instead of the bar, and nothing over or under that menu.
    suppressed: (t) => isCovered() || (editor.getMode() === "view" && FORMATTING.has(t.id)) || ((touch) => !!touch && (touch.isShown || t.id === "text-format"))(editor.touchMenu()) ||
      // A phone has the same tools in its bar. A tablet with a keyboard is used as with a mouse.
      (t.id === "text-format" && !!touchBar && runtime.touch?.menu !== false && runtime.touch?.selection !== false && touchLayoutOf(shell.root) !== "tablet"),
  });
  const whenCovered = new MutationObserver(() => { if (touchBar) manager.refresh(); });
  for (const p of panels) whenCovered.observe(p, { attributeFilter: ["class"] });
  teardown.signal.addEventListener("abort", () => whenCovered.disconnect(), { once: true });

  // Image bar (priority 30) — the highest, so a selected image always wins.
  // Run `fn` with the selected object's id (the image or equation the bar acts on).
  const withSelectedObject = (fn: (id: string) => void): void => {
    const id = editor.getSelectedObject();
    if (id) fn(id);
  };
  manager.register(
    createImageContextToolbar({
      anchorRect: () => editor.getSelectedObjectRect(),
      actions: {
        wrapInline: () => withSelectedObject((id) => editor.dispatch(setImageProps(id, { wrap: "block", align: "center" }))),
        wrapSquare: () => withSelectedObject((id) => editor.dispatch(setImageProps(id, { wrap: "square", align: "left" }))),
        alignLeft: () => editor.align("left"),
        alignCenter: () => editor.align("center"),
        alignRight: () => editor.align("right"),
        remove: () => {
          editor.deleteSelectedObject();
          editor.focus();
        },
      },
    }),
  );

  // Shape bar (priority 31) — a selected drawing shape (wins over the image bar).
  manager.register(
    createShapeContextToolbar({
      anchorRect: () => editor.getSelectedShapeRect(),
      canGroup: () => editor.canGroupShapes(),
      canUngroup: () => editor.canUngroupShape(),
      actions: {
        fill: (btn) => shapeFillPopover(btn),
        outline: (btn) => shapeOutlinePopover(btn),
        addText: () => { editor.addTextToSelectedShape(); },
        wrapInline: () => withSelectedObject((id) => editor.dispatch(setShapeProps(id, { wrap: "block", align: "center", anchor: null }))),
        wrapSquare: () => withSelectedObject((id) => editor.dispatch(setShapeProps(id, { wrap: "square", align: "left", anchor: null }))),
        layerBehind: () => withSelectedObject((id) => editor.dispatch(setShapeLayer(id, true))),
        layerInFront: () => withSelectedObject((id) => editor.dispatch(setShapeLayer(id, false))),
        alignLeft: () => editor.align("left"),
        alignCenter: () => editor.align("center"),
        alignRight: () => editor.align("right"),
        bringToFront: () => withSelectedObject((id) => editor.dispatch(bringShapeToFront(id))),
        sendToBack: () => withSelectedObject((id) => editor.dispatch(sendShapeToBack(id))),
        group: () => { editor.groupShapes(); editor.focus(); },
        ungroup: () => { editor.ungroupShape(); editor.focus(); },
        remove: () => {
          editor.deleteSelectedObject();
          editor.focus();
        },
      },
    }),
  );

  // Table bar (priority 28) — a multi-cell selection (2+ rows/columns).
  manager.register(
    createTableContextToolbar({
      anchorRect: () => editor.getCellSelectionRect(),
      actions: {
        mergeCells: () => editor.dispatch(mergeCellsCmd()),
        insertRowAbove: () => editor.dispatch(insertTableRowCmd("above")),
        insertRowBelow: () => editor.dispatch(insertTableRowCmd("below")),
        insertColumnLeft: () => editor.dispatch(insertTableColumnCmd("left")),
        insertColumnRight: () => editor.dispatch(insertTableColumnCmd("right")),
        deleteRow: () => editor.dispatch(deleteTableRowCmd()),
        deleteColumn: () => editor.dispatch(deleteTableColumnCmd()),
      },
    }),
  );

  // Hyperlink bar (priority 25) — a collapsed caret inside a link.
  manager.register(
    createLinkContextToolbar({
      linkUrl: () => editor.linkAtCaret(),
      canEdit: () => editor.getMode() !== "view",
      hasRangeSelection: isRangeSelection,
      inToc: () => editor.caretInToc(),
      anchorRect: () => editor.getSelectionAnchorRect(),
      actions: {
        open: (url) => window.open(url, "_blank", "noopener,noreferrer"),
        edit: (anchorEl, url) => openLinkDialog(anchorEl, url),
        copy: (url) => void navigator.clipboard?.writeText(url),
        remove: () => {
          editor.dispatch(setLinkCmd(null));
          editor.focus();
        },
      },
    }),
  );

  // Text format bar (priority 20) — over a range (always) or a caret (config.onCaret).
  if (config.floatingToolbar.enabled) {
    manager.register(
      createFloatingFormatBar({
        anchorRect: () => editor.getSelectionAnchorRect(),
        format: () => editor.currentFormat(),
        hasRangeSelection: isRangeSelection,
        fonts: () => toolbarFonts(config.fonts),
        pxToPt: (px) => Math.round(sharedPxToPt(px) * 2) / 2,
        focus: () => editor.focus(),
        config: config.floatingToolbar,
        runCustomButton,
        actions: {
          toggle: (key) => editor.toggleStyle(key),
          setFontFamily: (value) => editor.setCharStyle({ fontFamily: value }),
          setFontSizePt: (pt) => {
            if (Number.isFinite(pt)) editor.setCharStyle({ fontSizePx: clampSizePx(pt) });
          },
          setColor: (color) => editor.setCharStyle({ color }),
          setHighlight: (color) => editor.dispatch(toggleHighlight(color)),
          clearHighlight: () => editor.setCharStyle({ highlightColor: undefined }),
          clearFormatting: () => {
            editor.dispatch(clearCharFormatting());
            editor.dispatch(applyNamedStyle("Normal"));
          },
        },
      }),
    );
  }

  // Embedder-registered context toolbars (default priority 15, below the built-ins).
  const buildContext = (): ToolbarContext => ({
    format: editor.currentFormat(),
    selection: editor.getSelection(),
    hasRange: isRangeSelection(),
    linkUrl: editor.linkAtCaret(),
    selectionRect: () => editor.getSelectionAnchorRect(),
    objectRect: () => editor.getSelectedObjectRect(),
  });

  // Dispatch a command, then return focus to the editor so typing continues (the
  // context bars act on click, like the ribbon).
  const dispatchFocus = (cmd: Command): void => {
    editor.dispatch(cmd);
    editor.focus();
  };

  // Equation bar (priority 29) — a selected equation block.
  manager.register(
    createEquationContextToolbar({
      anchorRect: () => editor.getSelectedEquationRect(),
      canNumber: () => editor.canNumberEquation(editor.getSelectedObject() ?? ""),
      actions: {
        number: () => withSelectedObject((id) => { editor.numberEquation(id); editor.focus(); }),
        edit: () => editor.editSelectedEquation(), // opens the equation dialog — keep its focus
        alignLeft: () => withSelectedObject((id) => dispatchFocus(setEquationAlignCmd(id, "left"))),
        alignCenter: () => withSelectedObject((id) => dispatchFocus(setEquationAlignCmd(id, "center"))),
        alignRight: () => withSelectedObject((id) => dispatchFocus(setEquationAlignCmd(id, "right"))),
        remove: () => {
          editor.deleteSelectedObject();
          editor.focus();
        },
      },
    }),
  );

  // The box of a comment covers the line above. Whoever writes in the commented text needs to
  // see that line, so it comes with a click and goes with the next key.
  let clicked = false;
  app.addEventListener("pointerdown", () => { clicked = true; }, { capture: true, signal: teardown.signal });
  for (const type of ["keydown", "beforeinput"]) app.addEventListener(type, () => { clicked = false; }, { capture: true, signal: teardown.signal });

  // Review bar (priority 26) — caret inside a comment thread or a suggestion.
  manager.register(
    createReviewContextToolbar({
      review: () => {
        const at = editor.reviewAtCaret();
        if (editor.getMode() !== "view") return at?.kind === "comment" && !clicked ? null : at;
        return access === "comment" && at?.kind === "comment" ? at : null; // accepting changes the text
      },
      hasRangeSelection: isRangeSelection,
      anchorRect: () => editor.getSelectionAnchorRect(),
      actions: {
        accept: (id) => {
          editor.acceptSuggestion(id);
          editor.focus();
        },
        reject: (id) => {
          editor.rejectSuggestion(id);
          editor.focus();
        },
        open: (id) => editor.revealReview(id), // navigates to the thread — don't steal focus
        resolve: (id) => {
          editor.resolveThread(id);
          editor.focus();
        },
      },
    }),
  );

  // Citation bar (priority 25) — caret beside a citation, or the list of sources selected.
  manager.register(
    createCitationContextToolbar({
      target: () => (editor.getMode() === "view" || !features.on("citations") ? null : editor.citedAtCaret()),
      hasRangeSelection: isRangeSelection,
      anchorRect: (t) => {
        if (t.kind === "bibliography") return editor.getSelectedBlockRect();
        const r = editor.getSelectionAnchorRect();
        return r && { ...r, top: r.top - 14, height: r.height + 14 }; // the tab over a field says what it is
      },
      actions: {
        edit: (id) => editor.openCitation(id),
        remove: (id) => dispatchFocus(removeCitationCmd(id)),
        openSource: (tag) => editor.openSources(tag),
        listAll: (id, all) => dispatchFocus(setBibliographyCmd(id, all)),
        numberBy: (order) => dispatchFocus(setCitationOrderCmd(order)),
        removeList: () => {
          editor.deleteSelectedObject();
          editor.focus();
        },
      },
    }),
  );

  // Footnote/endnote bar (priority 24) — caret on a note reference marker.
  manager.register(
    createNoteContextToolbar({
      note: () => editor.noteAtCaret(),
      hasRangeSelection: isRangeSelection,
      anchorRect: () => editor.getSelectionAnchorRect(),
      actions: {
        goTo: (info) => {
          editor.goToNote(info.kind, info.id); // jumps into the note body
          editor.focus();
        },
        remove: (info) => dispatchFocus(deleteNoteCmd(info.kind, info.id)),
      },
    }),
  );

  // TOC bar (priority 22) — caret inside a Table-of-Contents entry.
  manager.register(
    createTocContextToolbar({
      inToc: () => editor.caretInToc(),
      inCaptionList: () => editor.captionListAtCaret() !== null,
      hasRangeSelection: isRangeSelection,
      anchorRect: () => editor.getSelectionAnchorRect(),
      update: () => {
        const list = editor.captionListAtCaret();
        if (list === null) return editor.openContentsUpdate();
        editor.dispatch(updateCaptionListCmd(list));
        editor.focus();
      },
    }),
  );

  // List-item bar (priority 18) — caret in a bulleted/numbered list.
  manager.register(
    createListContextToolbar({
      listKind: () => editor.currentFormat().listKind,
      hasRangeSelection: isRangeSelection,
      anchorRect: () => editor.getSelectionAnchorRect(),
      actions: {
        promote: () => dispatchFocus(changeListLevel(-1)),
        demote: () => dispatchFocus(changeListLevel(1)),
        removeList: () => dispatchFocus(toggleList(editor.currentFormat().listKind === "bullet" ? "bullet" : "decimal")),
      },
    }),
  );

  // Empty-paragraph insert menu (priority 16) — Notion-style ＋ on an empty line.
  // Reusable so both the ＋ chip and the "/" keyboard shortcut (S4) open it.
  const openInsertMenuAt = (clientX: number, clientY: number, slash = false): void => {
    {
        const insert = (cmd: Command): (() => void) => () => dispatchFocus(cmd);
        const entries: MenuEntry[] = [
          { kind: "item", label: say("ribbon.headingLevel", { level: 1 }), onClick: insert(applyNamedStyle("Heading1")) },
          { kind: "item", label: say("ribbon.headingLevel", { level: 2 }), onClick: insert(applyNamedStyle("Heading2")) },
          { kind: "item", label: say("ribbon.headingLevel", { level: 3 }), onClick: insert(applyNamedStyle("Heading3")) },
          { kind: "sep" },
          { kind: "item", label: say("ribbon.bulletedList"), onClick: insert(toggleList("bullet")) },
          { kind: "item", label: say("ribbon.numberedList"), onClick: insert(toggleList("decimal")) },
          { kind: "sep" },
          { kind: "item", label: say("ribbon.table"), onClick: insert(insertTable(3, 3)) },
          { kind: "item", label: say("ribbon.pageBreak"), onClick: insert(insertPageBreak()) },
          { kind: "item", label: say("ribbon.header"), onClick: () => editor.openHeaderFooter("header") },
          { kind: "item", label: say("ribbon.footer"), onClick: () => editor.openHeaderFooter("footer") },
          { kind: "submenu", label: say("ribbon.pageNumber"), items: pageNumberMenu(editor) },
          { kind: "item", label: say("ribbon.tableOfContents"), onClick: insertContents },
          { kind: "item", label: say("ribbon.footnote"), onClick: insert(insertFootnoteCmd()) },
          { kind: "item", label: say("ribbon.citation2"), feature: "citations", onClick: () => editor.openCitation() },
          { kind: "item", label: say("ribbon.bibliography"), feature: "citations", onClick: () => { editor.insertBibliography(); editor.focus(); } },
          { kind: "item", label: say("ribbon.caption"), feature: "captions", onClick: () => editor.openCaptionDialog() },
          { kind: "item", label: say("ribbon.listOfFigures"), feature: "captions", onClick: () => editor.openCaptionListDialog() },
          { kind: "item", label: say("ribbon.crossReference2"), feature: "captions", onClick: () => editor.openCrossReferenceDialog() },
          { kind: "sep" },
          // Shapes were reachable only from the ribbon Insert → shapes popover; surface
          // them in the inline ＋ menu too so inline-menu users can discover them (A4).
          {
            kind: "submenu",
            label: say("ribbon.groupShape"),
            icon: ICONS.shapeRect,
            items: [
              { kind: "item", label: say("shapes.rectangle"), icon: ICONS.shapeRect, onClick: () => editor.insertShape("rect") },
              { kind: "item", label: say("shapes.roundedRectangle"), icon: ICONS.shapeRoundRect, onClick: () => editor.insertShape("roundRect") },
              { kind: "item", label: say("shapes.ellipse"), icon: ICONS.shapeEllipse, onClick: () => editor.insertShape("ellipse") },
              { kind: "item", label: say("shapes.triangle"), icon: ICONS.shapeTriangle, onClick: () => editor.insertShape("triangle") },
              { kind: "item", label: say("shapes.diamond"), icon: ICONS.shapeDiamond, onClick: () => editor.insertShape("diamond") },
              { kind: "item", label: say("shapes.rightArrow"), icon: ICONS.shapeRightArrow, onClick: () => editor.insertShape("rightArrow") },
              { kind: "item", label: say("shapes.leftArrow"), icon: ICONS.shapeLeftArrow, onClick: () => editor.insertShape("leftArrow") },
              { kind: "item", label: say("shapes.line"), icon: ICONS.shapeLine, onClick: () => editor.insertShape("line") },
              { kind: "sep" },
              { kind: "item", label: say("shapes.textBox"), icon: ICONS.shapeTextBox, onClick: () => editor.insertTextBox() },
            ],
          },
        ];
        // Without a choice, the "/" was only that.
        showContextMenu(clientX, clientY, features.menu(entries), slash ? { focus: true, onClose: (_, chosen) => { if (!chosen) dispatchFocus(insertTextCmd("/")); } } : {});
    }
  };
  manager.register(
    createInsertMenuToolbar({
      onEmptyParagraph: () => editor.caretInEmptyParagraph(),
      anchorRect: () => editor.getSelectionAnchorRect(),
      openMenu: (anchorEl) => {
        const r = anchorEl.getBoundingClientRect();
        openInsertMenuAt(r.left, r.bottom + 2);
      },
    }),
  );

  // "/" at the start of an empty paragraph opens the block inserter — the keyboard
  // door into the ＋ Insert menu (S4). Skipped while a form control (filter box,
  // dialog input) has focus so it never hijacks a literal slash typed there.
  app.addEventListener("keydown", (e: KeyboardEvent) => {
    if (e.key !== "/" || e.ctrlKey || e.metaKey || e.altKey) return;
    const ae = document.activeElement;
    if (ae && (ae.tagName === "INPUT" || ae.tagName === "TEXTAREA" || ae.tagName === "SELECT")) return;
    if (!editor.caretInEmptyParagraph()) return;
    e.preventDefault();
    const r = editor.getSelectionAnchorRect();
    if (r) openInsertMenuAt(r.left, r.top + r.height + 4, true);
  });

  for (const spec of config.contextToolbars) {
    manager.register(createCustomContextToolbar(spec, { context: buildContext, runButton: runCustomButton }));
  }

  refreshContextToolbars = manager.refresh;
  scheduleRefreshContextToolbars = manager.scheduleRefresh;
}

// ---- page setup ------------------------------------------------------------
// Page layout lives in the draggable showPageLayout dialog (ui/pageLayout.ts),
// opened from the Layout-tab button above. The old inline preset panel was retired.

// ---- find & replace bar (Ctrl+F) -------------------------------------------
{
  const bar = document.createElement("div");
  bar.className = "cw-float-panel cw-find";
  bar.style.cssText =
    "position:fixed;top:46px;right:24px;display:none;gap:4px;align-items:center;flex-wrap:wrap;max-width:calc(100vw - 48px);box-sizing:border-box;" +
    "background:#fff;border:1px solid #dadce0;border-radius:8px;padding:6px 8px;" +
    "box-shadow:0 2px 8px rgba(0,0,0,.18);z-index:10;font-size:13px;";
  const mkInput = (placeholder: string, width: number): HTMLInputElement => {
    const i = document.createElement("input");
    i.placeholder = placeholder;
    i.setAttribute("aria-label", placeholder); // the field had no accessible name (L6)
    i.style.cssText = `width:${width}px;height:24px;border:1px solid #dadce0;border-radius:4px;padding:0 6px;font-size:13px;`;
    bar.appendChild(i);
    return i;
  };
  const mkBtn = (label: string, title: string, onClick: () => void): HTMLButtonElement => {
    const b = document.createElement("button");
    b.textContent = label;
    b.title = title;
    if (label.length === 1) b.setAttribute("aria-label", title.replace(/ \(.*\)$/, ""));
    b.style.cssText = "height:24px;border:none;background:transparent;cursor:pointer;font-size:13px;color:#3c4043;";
    b.addEventListener("click", onClick);
    bar.appendChild(b);
    return b;
  };
  const findInput = mkInput(say("ribbon.find"), 140);
  const counter = document.createElement("span");
  counter.style.cssText = "color:#80868b;min-width:40px;text-align:center;";
  counter.textContent = "";
  counter.setAttribute("aria-live", "polite"); // announce the match count to AT (L6)
  counter.setAttribute("aria-label", say("find.matchCount"));
  bar.appendChild(counter);
  const update = showMatches = (s: SearchState): void => {
    counter.textContent = s.total > 0 ? `${s.index}/${s.total}` : findInput.value ? say("find.noMatches") : "";
  };
  // Match-case / whole-word toggles (editor.search already accepts these).
  let matchCase = false;
  let wholeWord = false;
  const reSearch = (): void => {
    update(findInput.value ? editor.search(findInput.value, { matchCase, wholeWord }) : { index: 0, total: 0 });
  };
  const optBtn = (label: string, title: string, get: () => boolean, set: (v: boolean) => void): void => {
    const b = document.createElement("button");
    b.textContent = label;
    b.title = title;
    b.setAttribute("aria-label", title); // a real name, not just the "Aa"/"W" glyph (L6)
    b.style.cssText = "height:24px;min-width:26px;border:1px solid transparent;border-radius:4px;background:transparent;cursor:pointer;font-size:13px;font-weight:600;";
    const paint = (): void => {
      const on = get();
      b.setAttribute("aria-pressed", String(on)); // it's a toggle — expose its state
      b.style.background = on ? "#cfe3fb" : "transparent";
      b.style.borderColor = on ? "#b3d3f5" : "transparent";
      b.style.color = on ? "#0b57d0" : "#3c4043";
    };
    b.addEventListener("click", () => {
      set(!get());
      paint();
      reSearch();
      findInput.focus();
    });
    paint();
    bar.appendChild(b);
  };
  optBtn("Aa", say("find.matchCase"), () => matchCase, (v) => (matchCase = v));
  optBtn("W", say("find.matchWholeWordOnly"), () => wholeWord, (v) => (wholeWord = v));
  mkBtn("‹", say("find.previousKey"), () => update(editor.searchNav(-1)));
  mkBtn("›", say("find.nextKey"), () => update(editor.searchNav(1)));
  // Replace is an edit — only in editable mode. Find/navigate stay for the viewer.
  let replaceInput: HTMLInputElement | null = null;
  const replaceParts: HTMLElement[] = [];
  if (!readonly) {
    const replaceWith = (replaceInput = mkInput(say("common.replace"), 120));
    replaceParts.push(
      replaceWith,
      mkBtn(say("common.replace"), say("find.replaceCurrent"), () => update(editor.searchReplaceCurrent(replaceWith.value))),
      mkBtn(say("find.all"), say("find.replaceAll"), () => {
        const n = editor.searchReplaceAll(replaceWith.value);
        update(editor.search(findInput.value, { matchCase, wholeWord }));
        counter.textContent += ` ${say("find.replaced", { n })}`;
      }),
    );
  }
  // ⌘H hides the app on a Mac.
  const isReplaceKey = (ev: KeyboardEvent): boolean => (ev.ctrlKey || (ev.metaKey && ev.shiftKey)) && !ev.altKey && keyMatches("h", ev);
  let findSurface: SurfaceHandle | null = null;
  const close = (): void => {
    bar.style.display = "none";
    placeFind();
    editor.searchClear();
    findSurface?.release();
    findSurface = null;
    editor.focus();
  };
  mkBtn("×", say("find.closeKey"), close);
  markLanguage(bar);
  document.body.appendChild(bar);
  detachables.push(bar);

  placeFind = (): void => {
    if (!touchBar) return;
    const isOpen = bar.style.display === "flex";
    const layout = touchLayoutOf(shell.root);
    // Sideways there is hardly room for the text: while somebody searches the bars make some.
    shell.root.classList.toggle("cw-tb-away", isOpen && layout === "sideways");
    const { top, bottom } = touchBar.room();
    bar.style.setProperty("top", `${top + 6 - zeroOfFixed()}px`, "important");
    bar.style.setProperty("bottom", "auto", "important");
    // It is as wide as a phone: the text makes room for it, unless that would leave none.
    const room = isOpen && layout !== "tablet" && bottom - top > 120 ? `${bar.offsetHeight + 12}px` : "";
    shell.workarea.style.paddingTop = room;
    shell.workarea.style.background = room && getComputedStyle(app).backgroundColor;
    shell.workarea.style.setProperty("--cw-find", room || null); // and so do the panels at the side
  };
  closeFind = (): void => {
    if (bar.style.display === "flex") close();
  };
  openFind = (text): void => {
    if (text) findInput.value = text;
    const wasOpen = bar.style.display === "flex";
    bar.style.display = "flex";
    for (const part of replaceParts) part.hidden = editor.getMode() === "view";
    placeFind();
    findInput.select();
    findInput.focus();
    reSearch();
    // Register with the surface manager so the bar stacks ABOVE any open dialog
    // (it used to be z-index 10, behind them) and shares the one Escape handler.
    if (!wasOpen) findSurface = surfaces.open({ el: bar, close, kind: "overlay" });
  };

  findInput.addEventListener("input", reSearch);
  bar.addEventListener("keydown", (ev) => {
    if (ev.key === "F3") {
      update(editor.searchNav(ev.shiftKey ? -1 : 1));
      ev.preventDefault();
    } else if (isReplaceKey(ev) && replaceInput) {
      ev.preventDefault();
      replaceInput.focus();
    } else if (ev.key === "Enter" && ev.target instanceof HTMLInputElement) {
      update(editor.searchNav(ev.shiftKey ? -1 : 1));
      ev.preventDefault();
    }
    // Escape is handled centrally by the surface manager (closes the topmost).
    ev.stopPropagation(); // typing in the bar never reaches the editor keymap
  });
  window.addEventListener("keydown", (ev) => {
    if (!surfaces.ownsEvent(ev)) return;
    if ((ev.ctrlKey || ev.metaKey) && !ev.altKey && keyMatches("f", ev)) { // !altKey: AltGr is Ctrl+Alt
      ev.preventDefault();
      openFind();
    } else if (ev.defaultPrevented) {
      return; // the host's own shortcut
    } else if (isReplaceKey(ev) && replaceInput) {
      ev.preventDefault();
      openFind();
      if (findInput.value) replaceInput.focus();
    } else if (ev.key === "F3" && !ev.shiftKey && !ev.ctrlKey && !ev.altKey && !ev.metaKey) {
      ev.preventDefault();
      if (bar.style.display === "flex") update(editor.searchNav(1));
      else openFind();
    }
  }, { signal: teardown.signal });
}

// Dev hook for in-browser verification (break-rule scans, perf probes, and the
// snapshot/replay round-trip: serialize the doc at load, reconstruct from the
// editor's change log, compare). Last-mounted instance wins the global.
const persist = { serializeDocument, deserializeDocument, reconstruct, rehydrateDocMedia, mediaStore };
window.__cw = { doc, tree, engine, editor, createLayoutEngine, sampleDoc, stressDoc, persist, share: goOnlineWithCurrentDoc };
loadDialogsAhead();

// Hand the wrapper a control surface for the mounted editor.
// Disposer for the WebMCP agent tools (set below when runtime.agentTools is on).
let disposeAgentTools: (() => void) | null = null;

const handle: EditorHandle = {
  getDocument: () => editor.getDocument(),
  createChild: () => editor.createChild(),
  setDocument: (d) => setDocumentFromApi(d),
  openDocx: (file) => openDocxFile(file),
  exportDocx: (options) => exportBlob("docx", options?.tracked),
  exportPdf: () => exportBlob("pdf"),
  exportText,
  print,
  compareWith: (other) => compareWith(other),
  showHistory: () => showHistory(),
  share: () => goOnlineWithCurrentDoc(),
  getDocId: () => collabId,
  getShareLink: () => shareLink,
  getSelection: () => editor.getSelection(),
  focus: () => editor.focus(),
  insertText: (text) => editor.dispatch(insertTextCmd(text)),
  getMode: () => editor.getMode(),
  setMode: (mode) => editor.setMode(mode),
  getReview: () => editor.getReview(),
  getKnownUsers: () => editor.getKnownUsers(),
  setKnownUsers: (users) => editor.setKnownUsers((fromHost.knownUsers = users)),
  setDocumentTitle: (title) => setDocTitle(title),
  setSpellcheck: (spellcheck) => {
    editor.setSpellcheck((fromHost.spellcheck = spellcheck));
    refreshReviewButtons();
  },
  setFeatures: (options) => {
    features.set(options);
    showFeatures();
    refreshContextToolbars();
  },
  acceptSuggestion: (id) => editor.acceptSuggestion(id),
  rejectSuggestion: (id) => editor.rejectSuggestion(id),
  acceptAllSuggestions: () => editor.acceptAllSuggestions(),
  rejectAllSuggestions: () => editor.rejectAllSuggestions(),
  addComment: (body, mentions) => editor.addComment(body, mentions),
  replyToComment: (threadId, body, mentions) => editor.replyToComment(threadId, body, mentions),
  resolveThread: (threadId, resolved) => editor.resolveThread(threadId, resolved),
  showComment: async (threadId, options) => {
    const isThere = (): boolean => !teardown.signal.aborted && access !== "none" && rights.comments && editor.getReview().threads.some((t) => t.id === threadId);
    if (!isThere() && rights.comments) await sync?.reviewSettled(60_000);
    if (!isThere()) return false;
    showThread(threadId); // first, as it takes room from the pages
    editor.scrollToComment(threadId, options?.caret);
    return true;
  },
  runCommand: (id) => runRegisteredCommand(id),
  setCustomBlockData: (id, data) => editor.dispatch(setCustomBlockDataCmd(id, data)),
  setDecorations: (specs) => editor.setDecorations(specs),
  clearDecorations: () => editor.setDecorations([]),
  invalidateDecorations: () => editor.invalidateDecorations(),
  destroy: () => {
    disposeAgentTools?.(); // unregister WebMCP tools before tearing the editor down
    closeDevPanel(); // remove the floating inspector (body-level) if it's open
    unregisterMediaRetention(); // deliberately no eviction — see registerMediaRetention
    teardown.abort(); // drop every global window/document listener this instance added
    surfaces.dispose(); // close open dialogs/overlays and drop their Escape listener
    compactRO?.disconnect(); // ResizeObserver isn't signal-aware — stop it explicitly
    for (const el of detachables) el.remove(); // body-level floats (find bar, image bar, …)
    sync?.destroy();
    editor.destroy();
    if ((window.__cw as { editor?: unknown } | undefined)?.editor === editor) delete window.__cw;
    shell.root.remove();
  },
};
// Context for custom ribbon buttons: the handle + macro helpers (getSelection /
// insertText live on the handle) plus an event emitter and a teardown hook.
ribbonCtx = {
  ...handle,
  emit: (name, payload) => runtime.onEvent?.({ type: "custom", name, payload }),
  registerCleanup: (target) => {
    if (typeof target === "function") teardown.signal.addEventListener("abort", () => target(), { once: true });
    else detachables.push(target);
  },
};

// ===== commands + keymap registry (opt-in via the `commands` option) =========
// Register the embedder's commands, then wire their keybindings to one keydown
// listener on the editor container. The built-in editing keymap (input/keymap.ts)
// is bound on the SAME element earlier (during createEditor), so it fires first
// and calls preventDefault for its chords; we skip anything already handled
// (ev.defaultPrevented) so custom bindings can never clobber Ctrl+B/I/U/Z/Y or
// Ctrl+Enter. The editor's other shortcuts step aside for them (isHostShortcut). Listener is tied to teardown.signal, so destroy() removes it.
if (runtime.commands?.length) {
  for (const cmd of runtime.commands) {
    if (commandRegistry.has(cmd.id)) {
      console.warn(`[canvas-word] commands: duplicate command id "${cmd.id}" ignored`);
      continue;
    }
    commandRegistry.set(cmd.id, cmd);
  }
  const { bindings, conflicts, duplicateIds } = hostShortcuts;
  for (const c of conflicts)
    console.warn(`[canvas-word] commands: keybinding "${c.raw}" for "${c.commandId}" is already bound to "${c.heldBy}" — ignored`);
  for (const id of duplicateIds)
    console.warn(`[canvas-word] commands: duplicate command id "${id}" ignored`);
  if (bindings.length) {
    app.addEventListener(
      "keydown",
      (ev) => {
        if (ev.defaultPrevented) return; // built-in chords win
        for (const b of bindings) {
          if (chordMatches(b.chord, ev, isMac)) {
            ev.preventDefault();
            runRegisteredCommand(b.commandId);
            return;
          }
        }
      },
      { signal: teardown.signal },
    );
  }
}

runtime.onLoadProgress?.({ phase: "ready", percent: 1, loaded: 0, total: 0 });
runtime.onReady?.(handle);
runtime.onEvent?.({ type: "ready" });

// WebMCP agent tooling (opt-in). Lazy-load the polyfill + bridge so non-agent
// embedders never pull them into their bundle; initialize navigator.modelContext,
// then register the tools wrapping the live editor.
if (runtime.agentTools) {
  const cfg = typeof runtime.agentTools === "object" ? runtime.agentTools : {};
  void Promise.all([import("@mcp-b/global"), import("./agent/webmcp")])
    .then(([global, bridge]) => {
      if (teardown.signal.aborted) return; // destroyed while these loaded
      global.initializeWebModelContext();
      disposeAgentTools = bridge.registerAgentTools(
        editor,
        { docId: () => collabId, setDocument: setDocumentFromApi },
        cfg,
      );
    })
    .catch((e) => console.error("[wordcanvas] failed to enable agent tools:", e));
}
}
