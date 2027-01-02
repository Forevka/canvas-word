// The tools for fingers, on phones and tablets: a bar at the top, one above the keyboard, and all
// of the ribbon behind "...". The buttons are the ribbon's own, which stays as it is and isn't
// shown: what a host adds, moves or leaves out there is the same here. Loaded only where a finger
// is the main way to point.

import { ICONS } from "./icons";
import { seenOfWindow, shadowsAround, zeroOfFixed } from "../paint/intoView";
import type { MenuEntry } from "./contextMenu";
import { SIZES_BESIDE, SIZES_INSIDE } from "./touchSizes";
import { isFramed as isInFrame, shortName, touchLayoutOf, unseen, type TouchLayout } from "./touchLayout";
import { say } from "../texts/en/touch";
import { markLanguage } from "../texts/texts";

/** Who uses it: may change the text, only comment, or only read. None where nothing could be opened. */
export type TouchRole = "write" | "comment" | "read" | "none";

export interface TouchBarDeps {
  root: HTMLElement;
  workarea: HTMLElement;
  /** What scrolls the pages. */
  app: HTMLElement;
  statusbar: HTMLElement;
  /** The ribbon's panels. They are in the sheet while this is here. */
  bodies: HTMLElement;
  /** The document's name and whether it is saved. */
  identity: HTMLElement;
  modes: HTMLSelectElement;
  undo: HTMLButtonElement;
  redo: HTMLButtonElement;
  save: HTMLButtonElement;
  /** Opens the comments and suggestions, in the ribbon's header. */
  review: HTMLButtonElement;
  role(): TouchRole;
  isViewing(): boolean;
  isEmpty(): boolean;
  /** The tabs this person has now, in their order. */
  tabs(): { id: string; label: string; isPassing: boolean }[];
  showTab(id: string): void;
  tabOf(item: string): string | undefined;
  /** A tool of the ribbon, unless it is left out. */
  item(id: string): HTMLElement | null;
  items(): { id: string; el: HTMLElement; tab: string }[];
  commands(): { label: string; run(): void }[];
  styles(): { name: string; isCurrent: boolean; apply(): void }[];
  /** Tools that the ribbon has beside its tabs. */
  others: { label: string; el: HTMLButtonElement }[];
  /** The id of a host's button that is always in view. */
  pinned: string | undefined;
  /** What a host offers to those who only read. */
  forReaders: { label: string; icon: string | undefined; run(): void }[];
  find(): void;
  closeFind(): void;
  toggleReview(): void;
  toggleNavigator(): void;
  openMenu(at: HTMLElement, entries: MenuEntry[]): void;
  focus(): void;
  /** Somebody begins to write on a small screen, or is done. */
  onWriting(isWriting: boolean): void;
  /** Whether the keyboard comes with the focus. */
  setKeyboard(isWanted: boolean): void;
  /** Does something that makes the pages' part of the editor smaller, and keeps the caret in it. */
  keepCaretSeen(change: () => void): void;
  /** The bars, or what is seen of the page, are somewhere else. */
  onPlaced(): void;
  startsWriting: boolean;
  signal: AbortSignal;
}

export interface TouchBar {
  /** Another document, other rights, other tools. */
  render(): void;
  /** Goes there by key. */
  focus(): void;
  /** What is at the caret. */
  sync(): void;
  /** The keyboard came or went. */
  place(): void;
  /** The button that was pressed instead of one that isn't shown. */
  standIn(): HTMLElement | null;
  /** Something in a list that a tool had opened was chosen. */
  chosen(): void;
  isWriting(): boolean;
  /** What is open has taken the keyboard away, and nothing may call it back meanwhile. */
  isInTheWay(): boolean;
  /** What is left between the bars. */
  room(): { top: number; bottom: number };
  /** The same right after something has scrolled, before the bars have followed. */
  roomAnew(): { top: number; bottom: number };
}

const svg = (d: string): string => `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${d}</svg>`;
const DONE = svg('<path d="m5 12.5 4.5 4.5L19 7.5"/>');
const FIND = svg('<circle cx="10.5" cy="10.5" r="6"/><path d="m15 15 5 5"/>');
const PENCIL = svg('<path d="M4 20l1-4.5L16 4.5a2.1 2.1 0 0 1 3 0l.5.5a2.1 2.1 0 0 1 0 3L8.5 19 4 20zM14 6.500l3.5 3.5"/>');
const MORE = '<svg viewBox="0 0 24 24" fill="currentColor" aria-hidden="true"><circle cx="5" cy="12" r="1.9"/><circle cx="12" cy="12" r="1.9"/><circle cx="19" cy="12" r="1.9"/></svg>';
const PLUS = svg('<path d="M12 5v14M5 12h14"/>');
const LOCK = svg('<rect x="5.5" y="11" width="13" height="9" rx="1.5"/><path d="M8.5 11V8a3.5 3.5 0 0 1 7 0v3"/>');
const COMMENTS = svg('<path d="M4 5h16v11H11l-4 4v-4H4z"/>');
const KEYS_AWAY = svg('<rect x="3" y="4" width="18" height="10" rx="1.5"/><path d="M7 7.500h.01M11 7.500h.01M15 7.500h.01M8 11h8m-7 6 3 3 3-3"/>');
const BACK = svg('<path d="m14.5 6-6 6 6 6"/>');
const CLOSE = svg('<path d="m6 6 12 12M18 6 6 18"/>');
const GO = svg('<path d="m9.5 6 6 6-6 6"/>');

const CSS = `
:where(.cw-touched){--cw-tb-bg:#fff;--cw-tb-fg:#25262a;--cw-tb-soft:#5f6368;--cw-tb-line:#dfe1e5;--cw-tb-press:#eceef1;--cw-tb-accent:#1a5fb4;--cw-tb-on:#dce8fa;}
:where(:root[data-theme="dark"] .cw-touched){--cw-tb-bg:#202124;--cw-tb-fg:#e8eaed;--cw-tb-soft:#a8adb4;--cw-tb-line:#3c4043;--cw-tb-press:#35373b;--cw-tb-accent:#8ab4f8;--cw-tb-on:#2f415c;}
.cw-tb{flex:0 0 auto;display:flex;align-items:center;box-sizing:border-box;height:44px;padding:0 2px;background:var(--cw-tb-bg);color:var(--cw-tb-fg);z-index:45;user-select:none;-webkit-user-select:none;-webkit-touch-callout:none;position:relative;}
.cw-tb[hidden],.cw-tb-away .cw-tb{display:none;}
.cw-tb-top{border-bottom:1px solid var(--cw-tb-line);}
.cw-tb-low{border-top:1px solid var(--cw-tb-line);height:48px;}
[data-cw-bar=sideways] .cw-tb-low{height:44px;}
[data-cw-bar=tablet] .cw-tb{height:52px;padding:0 8px;gap:2px;}
.cw-tb-tools{display:flex;align-items:center;flex:1 1 auto;min-width:0;justify-content:space-between;}
[data-cw-bar=tablet] .cw-tb-tools{justify-content:flex-start;gap:2px;}
.cw-tb-space{flex:1 1 0;min-width:0;}
.cw-tb-sep{flex:0 0 1px;height:24px;margin:0 5px;background:var(--cw-tb-line);}
.cw-tb-btn{flex:0 0 auto;display:inline-flex;align-items:center;justify-content:center;gap:2px;min-width:44px;height:44px;padding:0;box-sizing:border-box;border:0;border-radius:8px;background:none;color:inherit;font:inherit;font-size:18px;cursor:pointer;-webkit-tap-highlight-color:transparent;touch-action:manipulation;}
.cw-tb-btn svg{width:22px;height:22px;}
.cw-tb-btn:active{background:var(--cw-tb-press);}
.cw-tb-btn.on{background:var(--cw-tb-on);color:var(--cw-tb-accent);}
.cw-tb-btn:disabled{opacity:.35;}
.cw-tb-btn:focus-visible,.cw-tb-sheet :is(button,input,select):focus-visible{outline:2px solid var(--cw-tb-accent);outline-offset:-2px;}
.cw-tb-btn.cw-tb-main{color:var(--cw-tb-accent);}
.cw-tb-btn .row{display:flex;}.cw-tb-btn .rib-swatch{flex-direction:column;}
.cw-tb-swatch{flex-direction:column;gap:1px;}.cw-tb-swatch .bar{width:20px;height:4px;border-radius:2px;}
.cw-tb-chip{justify-content:space-between;min-width:0;padding:0 10px;border:1px solid var(--cw-tb-line);height:36px;font-size:15px;position:relative;margin:0 3px;}
.cw-tb-chip::before{content:"";position:absolute;inset:-5px 0;}
.cw-tb-chip span{overflow:hidden;text-overflow:ellipsis;white-space:nowrap;max-width:92px;}
[data-cw-bar=tablet] .cw-tb-chip span{max-width:130px;}
.cw-tb-chip::after{content:"";flex:0 0 auto;width:6px;height:6px;margin:-4px 1px 0 8px;border:solid currentColor;border-width:0 1.500px 1.500px 0;transform:rotate(45deg);}
.cw-tb .cw-tb-out{display:none;}
.cw-tb-tight{gap:0 !important;padding:0 2px !important;}.cw-tb-tight .cw-tb-sep{display:none;}.cw-tb-tight .cw-tb-chip{margin:0 2px;padding:0 7px;}.cw-tb-tight .cw-tb-chip span{max-width:74px;}.cw-tb-tight[lang] .cw-tb-chip span{max-width:80px;}
.cw-tb-role{display:flex;align-items:center;gap:8px;padding-left:12px;color:var(--cw-tb-soft);font-size:16px;min-width:0;}
.cw-tb-role svg{width:20px;height:20px;flex:0 0 auto;}
.cw-tb .cw-doc-ident{flex:1 1 auto;justify-content:center;max-width:none;padding:0 6px;}
.cw-tb .cw-doc-title{max-width:none;font-size:16px;color:var(--cw-tb-fg);}
.cw-tb .cw-save-text{display:none;}
.cw-tb .cw-save{padding:14px 8px;margin:-14px -8px;cursor:pointer;}
.cw-tb-writing .cw-doc-ident{flex:0 0 auto;}
.cw-tb-writing .cw-doc-title{display:none;}
.cw-touched .cw-fidelity{min-height:32px;}
/* What it takes the place of */
.cw-touched > :is(.cw-toolbar,.cw-statusbar,.cw-skip){display:none !important;}
.cw-tb-high{border-top:0;border-bottom:1px solid var(--cw-tb-line);}
.cw-tb-sheet{position:absolute;inset:var(--cw-tb-above,0px) 0 var(--cw-tb-below,0px);z-index:60;display:flex;flex-direction:column;background:var(--cw-tb-bg);color:var(--cw-tb-fg);font-size:16px;}
.cw-tb-sheet[hidden]{display:none;}
.cw-tb-sheet.cw-tb-half{top:auto;height:max(56% - .56*(var(--cw-tb-above,0px) + var(--cw-tb-below,0px)),min(230px,100%));border-top:1px solid var(--cw-tb-line);border-radius:12px 12px 0 0;box-shadow:0 -6px 24px rgba(0,0,0,.18);}
[data-cw-bar=tablet] .cw-tb-sheet{inset:calc(var(--cw-tb-above,0px) + 4px) 8px auto auto;width:400px;height:auto;max-height:calc(100% - 12px - var(--cw-tb-above,0px) - var(--cw-tb-below,0px));border:1px solid var(--cw-tb-line);border-radius:12px;box-shadow:0 10px 36px rgba(0,0,0,.24);overflow:hidden;}
.cw-tb-head{flex:0 0 auto;display:flex;align-items:center;min-height:48px;padding:0 4px;border-bottom:1px solid var(--cw-tb-line);}
.cw-tb-head h2{flex:1 1 auto;margin:0;padding:0 8px;font-size:17px;font-weight:600;min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;}
.cw-tb-search{flex:1 1 auto;min-width:0;height:44px;margin:0 4px 0 8px;padding:0 12px;box-sizing:border-box;border:1px solid var(--cw-tb-line);border-radius:10px;background:none;color:inherit;font:inherit;font-size:16px;}
.cw-tb-list{flex:1 1 auto;min-height:0;overflow-y:auto;overscroll-behavior:contain;padding-bottom:8px;}
.cw-tb-list h3,.cw-tb-sheet .rib-label{margin:0;padding:14px 16px 6px;font-size:13px;font-weight:600;color:var(--cw-tb-soft);text-align:left;}
.cw-tb-row{display:flex;align-items:center;gap:12px;width:100%;min-height:48px;padding:4px 16px;box-sizing:border-box;border:0;background:none;color:inherit;font:inherit;text-align:left;cursor:pointer;-webkit-tap-highlight-color:transparent;}
.cw-tb-row:active{background:var(--cw-tb-press);}
.cw-tb-row:disabled{opacity:.4;}
.cw-tb-row > svg{width:22px;height:22px;flex:0 0 auto;}
.cw-tb-row > span{flex:1 1 auto;min-width:0;}
.cw-tb-row > small{flex:0 1 auto;font-size:14px;color:var(--cw-tb-soft);text-align:right;}
.cw-tb-row > .cw-tb-icon{flex:0 0 22px;display:inline-flex;justify-content:center;font-size:17px;}
.cw-tb-icon svg{width:22px;height:22px;}
.cw-tb-sheet .cw-mode-select{flex:0 0 auto;height:44px;font-size:16px;background:var(--cw-tb-bg);color:inherit;border-color:var(--cw-tb-line);}
.cw-tb-none{padding:20px 16px;color:var(--cw-tb-soft);}
/* The ribbon's own groups, as a list */
.cw-tb-sheet .rib-bodies{display:block !important;flex:1 1 auto;min-height:0;overflow-y:auto;overscroll-behavior:contain;background:none;border:0;padding-bottom:10px;}
.cw-tb-sheet .rib-bodies[hidden]{display:none !important;}
.cw-tb-sheet .rib-panel{min-height:0;padding:0;overflow:visible;}
.cw-tb-sheet .rib-panel::before,.cw-tb-sheet .rib-group::before,.cw-tb-sheet .rib-fold{display:none !important;}
.cw-tb-sheet .rib-panel.active{display:block;}
.cw-tb-sheet .rib-group{display:flex;flex-direction:column;align-items:stretch;padding:0;}
.cw-tb-sheet .rib-label{display:block !important;order:-1;}
.cw-tb-sheet :is(.rib-controls,.rib-rows,.rib-row){display:block !important;position:static;padding:0;border:0;box-shadow:none;background:none;min-height:0;}
.cw-tb-sheet :is(.rib-controls,.rib-row) > div:not(.rib-gallery){width:auto !important;min-width:0;}
.cw-tb-sheet [data-ribbon-item*=".sep"]{display:none !important;}
.cw-tb-sheet button.rib-btn{display:flex;flex-direction:row;justify-content:flex-start;align-items:center;gap:12px;width:100% !important;min-width:44px !important;height:auto;min-height:48px;padding:4px 16px !important;box-sizing:border-box;border:0;border-radius:0;background:none;color:inherit;font:inherit;font-size:16px;text-align:left;cursor:pointer;-webkit-tap-highlight-color:transparent;}
.cw-tb-sheet button.rib-btn:active{background:var(--cw-tb-press);}
.cw-tb-sheet button.rib-btn.active{background:var(--cw-tb-on);color:var(--cw-tb-accent);}
.cw-tb-sheet button.rib-btn:disabled{opacity:.4;}
.cw-tb-sheet button.rib-btn svg:not(.caret){width:22px;height:22px;flex:0 0 auto;}
.cw-tb-sheet button.rib-btn svg.caret{width:10px;height:10px;margin-left:auto;order:3;flex:0 0 auto;}
.cw-tb-sheet button.rib-btn > span[aria-hidden]{flex:0 0 22px;display:inline-flex;justify-content:center;}
.cw-tb-sheet button.rib-btn[data-name]::after{content:attr(data-name);order:2;min-width:0;}
.cw-tb-sheet button.rib-btn .big-cap{display:none;}
.cw-tb-sheet button.rib-swatch > .bar{flex:0 0 22px;height:5px;margin:0;order:1;}
.cw-tb-sheet .cw-tb-split{display:flex !important;align-items:stretch;}
.cw-tb-sheet .cw-tb-split > button.rib-btn:first-child{flex:1 1 auto;width:auto !important;}
.cw-tb-sheet .cw-tb-split > button.rib-btn:not(:first-child){flex:0 0 56px;width:56px !important;justify-content:center;}
.cw-tb-sheet .cw-tb-split > button.rib-btn:not(:first-child) svg.caret{margin:0;}
.cw-tb-sheet .cw-tb-split > input{flex:1 1 auto;}
.cw-tb-sheet .rib-bodies :is(select,input){width:calc(100% - 32px) !important;height:44px !important;margin:2px 16px;padding:0 10px !important;box-sizing:border-box;font-size:16px;border:1px solid var(--cw-tb-line);border-radius:8px;background:var(--cw-tb-bg);color:inherit;}
.cw-tb-sheet .rib-gallery{max-width:none;height:auto;margin:0 16px;padding:6px;border-color:var(--cw-tb-line);background:none;}
.cw-tb-sheet .style-card{width:92px;height:60px;}
.cw-tb-found{animation:cw-tb-found 1.600s;}
@keyframes cw-tb-found{0%,60%{box-shadow:inset 0 0 0 2px var(--cw-tb-accent);}}
@media (prefers-reduced-motion:reduce){.cw-tb-found{outline:2px solid var(--cw-tb-accent);animation:none;}}
.cw-tb-page{position:absolute;left:50%;bottom:calc(12px + var(--cw-tb-below,0px));transform:translateX(-50%);z-index:35;padding:6px 12px;border-radius:14px;background:rgba(32,33,36,.82);color:#fff;font-size:13px;white-space:nowrap;pointer-events:none;opacity:0;transition:opacity .2s;}
.cw-tb-page.shown{opacity:1;}
`;

/** Presses a tool for somebody who pressed something else: with a finger, unless it was a key. */
const press = (tool: HTMLElement): void => {
  const { event } = window;
  const detail = event instanceof MouseEvent ? event.detail : 0;
  tool.dispatchEvent(new MouseEvent("click", { bubbles: true, cancelable: true, composed: true, detail }));
};

const REVIEW = "review.comments.review-pane-comments-and-suggestions";
const DOWNLOADS: [string, string][] = [["file.export.export-to-docx", "Word"], ["file.export.export-to-pdf", "PDF"], ["file.export.export-as-a-web-page", ""]];
const FONT = "home.font.";
const PARA = "home.paragraph.";

/** A sheet of ours in the page or in a web component, for as long as an editor there needs it. */
const uses = new WeakMap<Node, Map<string, { el: HTMLStyleElement; times: number }>>();
function useSheet(place: Document | ShadowRoot, id: string, css: string, signal: AbortSignal): void {
  const all = uses.get(place) ?? uses.set(place, new Map()).get(place)!;
  let sheet = all.get(id);
  if (!sheet) {
    // The host may have copied one into its web component itself.
    sheet = { el: (place.getElementById(id) as HTMLStyleElement | null) ?? Object.assign(document.createElement("style"), { id }), times: 0 };
    all.set(id, sheet);
    sheet.el.textContent = css;
    (place instanceof Document ? place.head : place).append(sheet.el);
  }
  const used = sheet;
  used.times++;
  signal.addEventListener("abort", () => {
    if (--used.times) return;
    used.el.remove();
    all.delete(id);
  }, { once: true });
}
const SEEN_ID = "cw-touch-seen";
const BESIDE_ID = "cw-touch-beside";
/** What the keyboard leaves of the window, for the dialogs beside the editor. In a sheet of ours: nothing is set on the host's elements. */
export function setSeen(top: number, height: number): void {
  const css = `:root{--cw-seen-top:${top}px;--cw-seen-height:${height}px;}`;
  const sheet = document.getElementById(SEEN_ID);
  if (sheet && sheet.textContent !== css) sheet.textContent = css;
}

/** Nothing can be put above the keyboard there. */
const isFramed = isInFrame();

export function createTouchBar(deps: TouchBarDeps): TouchBar {
  const { root, workarea, bodies, signal } = deps;
  useSheet(document, "cw-touch-bar", CSS + SIZES_INSIDE, signal);
  useSheet(document, SEEN_ID, "", signal);
  useSheet(document, BESIDE_ID, SIZES_BESIDE, signal);
  // A web component has its own copy of the styles, made before this was loaded.
  const [around] = shadowsAround(root);
  if (around) useSheet(around, "cw-touch-bar", CSS + SIZES_INSIDE, signal);
  // What opens beside an editor doesn't say whose it is. It belongs to the one that was used last, which may have the ribbon.
  const onUse = (e: Event): void => {
    const used = e.composedPath().find((n) => n instanceof Element && n.classList.contains("wordcanvas-root")) as Element | undefined;
    const sheet = document.getElementById(BESIDE_ID) as HTMLStyleElement | null;
    if (used && sheet) sheet.disabled = !used.classList.contains("cw-touched");
  };
  for (const type of ["pointerdown", "focusin"]) window.addEventListener(type, onUse, { capture: true, signal });
  let layout: TouchLayout = touchLayoutOf(root);
  let isWriting = deps.startsWriting;
  /** False after somebody only looked at it for a while: then they go on writing. */
  let wasOpen: false | undefined;
  const el = <K extends keyof HTMLElementTagNameMap>(tag: K, cls: string): HTMLElementTagNameMap[K] => Object.assign(document.createElement(tag), { className: cls });

  /** In a web component the document only knows its host. */
  const active = (): HTMLElement | null => (root.getRootNode() as Document | ShadowRoot).activeElement as HTMLElement | null;

  const [top, low] = [el("div", "cw-tb cw-tb-top"), el("div", "cw-tb cw-tb-low")];
  for (const [bar, name] of [[top, say("touch.document")], [low, say("touch.formatting")]] as const) {
    bar.setAttribute("role", "toolbar");
    bar.setAttribute("aria-label", name);
  }
  const sheet = el("div", "cw-tb-sheet");
  sheet.hidden = true;
  sheet.setAttribute("role", "dialog");
  const pill = el("div", "cw-tb-page");
  pill.setAttribute("aria-hidden", "true"); // the page is in the word count, too
  root.prepend(top);
  if (isFramed) top.after(low);
  else root.append(low);
  low.classList.toggle("cw-tb-high", isFramed);
  workarea.append(pill, sheet);
  // The text keeps the keyboard and the selection, whatever is pressed.
  for (const part of [top, low, sheet]) {
    markLanguage(part);
    part.addEventListener("mousedown", (e) => {
      if (!(e.target as Element).closest("input, select")) e.preventDefault();
    });
  }

  for (const bar of [top, low]) {
    // As in the ribbon: the arrow keys go along it, Escape goes back to the text.
    bar.addEventListener("keydown", (e) => {
      const all = [...bar.querySelectorAll<HTMLElement>(".cw-tb-btn:not(:disabled, .cw-tb-out)")];
      const at = all.indexOf(active()!);
      if (e.key === "Escape" && sheet.hidden) deps.focus();
      else if (at >= 0 && (e.key === "ArrowRight" || e.key === "ArrowLeft")) all.at((at + (e.key === "ArrowRight" ? 1 : -1)) % all.length)!.focus();
      else return;
      e.preventDefault();
      e.stopPropagation();
    });
  }

  // ---- the ribbon's panels come in here -----------------------------------

  const [head, list] = [el("div", "cw-tb-head"), el("div", "cw-tb-list")];
  sheet.append(head, list, bodies);
  /** Each tool gets its name beside it. Hosts can add some at any time. */
  const nameTools = (): void => {
    for (const b of bodies.querySelectorAll<HTMLElement>("button.rib-btn")) {
      b.removeAttribute("tabindex");
      const isArrow = b.children.length === 1 && b.firstElementChild!.classList.contains("caret") && !b.textContent!.trim();
      const own = [...b.childNodes].filter((n) => !(n instanceof Element && (n.getAttribute("aria-hidden") || n.classList.contains("big-cap")))).map((n) => n.textContent ?? "").join("").trim();
      const name = isArrow || own.length > 2 ? "" : b.querySelector(".big-cap")?.textContent?.trim() || shortName(b.title || b.getAttribute("aria-label") || "");
      if (name) b.dataset["name"] = name;
      const wrap = b.parentElement!;
      if (wrap.dataset["ribbonItem"]) wrap.classList.add("cw-tb-split");
    }
    for (const f of bodies.querySelectorAll<HTMLElement>("select, input")) {
      f.removeAttribute("tabindex");
      if (!f.getAttribute("aria-label")) f.setAttribute("aria-label", shortName(f.title));
    }
  };

  // ---- the sheet -----------------------------------------------------------

  let isHalf = false;
  /** It took the keyboard away, which comes back with the text. */
  let owesKeyboard = false;
  let openedBy: HTMLElement | null = null;
  const close = (): void => {
    if (sheet.hidden) return;
    sheet.hidden = true;
    openedBy?.setAttribute("aria-expanded", "false");
    openedBy = null;
    // A tool may have gone to a field of its own.
    const at = active() ?? document.activeElement;
    if (owesKeyboard && (!at || at === document.body || sheet.contains(at))) deps.focus();
    owesKeyboard = false;
  };
  const headWith = (title: string, back: boolean): void => {
    const [h, x] = [el("h2", ""), button(CLOSE, say("common.close"), close)];
    h.textContent = title;
    head.replaceChildren(...(back ? [button(BACK, say("touch.allTools"), () => showAll())] : []), h, x);
    sheet.setAttribute("aria-label", title);
  };
  const show = (by: HTMLElement | null, half: boolean): void => {
    if (sheet.hidden) deps.closeFind(); // it would be over this
    isHalf = half && layout === "phone";
    sheet.classList.toggle("cw-tb-half", isHalf);
    sheet.hidden = false;
    openedBy?.setAttribute("aria-expanded", "false");
    if (by) openedBy = by;
    openedBy?.setAttribute("aria-expanded", "true");
    // All of it needs the room of the keyboard.
    if (isHalf || layout === "tablet" || !isWriting || deps.role() !== "write" || deps.isViewing()) return;
    if (!deps.app.contains(active())) return;
    owesKeyboard = true;
    active()?.blur();
  };
  const showTab = (id: string, by: HTMLElement | null = null, half = false, back = true): void => {
    const tab = deps.tabs().find((t) => t.id === id);
    if (!tab) return;
    nameTools();
    deps.showTab(id);
    headWith(tab.label, back);
    list.hidden = true;
    bodies.hidden = false;
    show(by, half);
    bodies.scrollTop = 0;
  };
  const row = (label: string, icon: string, run: (row: HTMLElement) => void, hint = ""): HTMLButtonElement => {
    const b = el("button", "cw-tb-row");
    b.type = "button";
    const [name, small, pic] = [el("span", ""), el("small", ""), el("span", "cw-tb-icon")];
    name.textContent = label;
    small.textContent = hint;
    pic.setAttribute("aria-hidden", "true");
    pic.innerHTML = icon;
    b.append(...(icon ? [pic] : []), name, ...(hint ? [small] : []));
    b.addEventListener("click", () => run(b));
    return b;
  };
  /** Left out by a class that is on the editor, such as `.cw-commenter`. */
  const isOffered = (e: HTMLElement): boolean => getComputedStyle(e).display !== "none";
  const isShown = (e: HTMLElement): boolean => !e.classList.contains("cw-off") && !e.closest(".cw-off") && getComputedStyle(e).display !== "none";

  /** Goes to a tool in its tab, and presses it unless it is a field. */
  const goTo = (tab: string, tool: HTMLElement, isPressed: boolean): void => {
    showTab(tab);
    tool.scrollIntoView({ block: "center" });
    if (isPressed) return press(tool);
    tool.classList.add("cw-tb-found");
    setTimeout(() => tool.classList.remove("cw-tb-found"), 1600);
  };
  const searched = (text: string): HTMLElement[] => {
    const words = text.toLowerCase().split(/\s+/).filter(Boolean);
    const isMatch = (name: string): boolean => words.every((w) => name.toLowerCase().includes(w));
    const tabs = new Map(deps.tabs().map((t) => [t.id, t.label]));
    const seen = new Set<string>();
    const found: HTMLElement[] = [];
    for (const { el: item, tab } of deps.items()) {
      const label = tabs.get(tab);
      if (label === undefined || !isShown(item)) continue;
      const group = item.closest(".rib-group")?.querySelector(".rib-label")?.textContent ?? "";
      for (const tool of item.matches("button, select, input") ? [item] : item.querySelectorAll<HTMLElement>("button, select, input")) {
        const name = tool.title || tool.getAttribute("aria-label") || tool.dataset["name"] || tool.textContent!.trim();
        const short = tool.dataset["name"] || shortName(name);
        if (!isMatch(`${short} ${name} ${label} ${group}`) || seen.has(name)) continue;
        seen.add(name);
        const opens = !!tool.querySelector(".caret");
        const isOff = (tool as HTMLButtonElement).disabled;
        const r = row(shortName(name) || short, tool instanceof HTMLButtonElement && !tool.querySelector(":scope > .caret:only-child") ? iconOf(tool) : "", () => {
          if (opens || !(tool instanceof HTMLButtonElement)) return goTo(tab, tool, opens);
          close();
          press(tool);
        }, label);
        r.disabled = isOff;
        // What begins with it comes first.
        if (short.toLowerCase().startsWith(text.toLowerCase())) found.unshift(r);
        else found.push(r);
      }
    }
    for (const { label, el: tool } of deps.others) if (isOffered(tool) && isMatch(label)) found.push(row(label, "", () => (leave(), press(tool))));
    for (const { label, run } of deps.commands()) if (isMatch(label)) found.push(row(label, "", () => (close(), run())));
    return found;
  };
  const showAll = (by: HTMLElement | null = null): void => {
    const search = el("input", "cw-tb-search");
    search.type = "search";
    search.placeholder = say("touch.searchAllTools");
    search.setAttribute("aria-label", say("touch.searchAllTools"));
    search.setAttribute("enterkeyhint", "search");
    head.replaceChildren(search, button(CLOSE, say("common.close"), close));
    sheet.setAttribute("aria-label", say("touch.allTools"));
    nameTools();
    const all = (): HTMLElement[] => {
      const title = el("h3", "");
      title.textContent = say("touch.allTools");
      const tabs = deps.tabs().map((t) => ({ ...t, row: row(t.label, "", () => showTab(t.id), "") }));
      for (const t of tabs) t.row.insertAdjacentHTML("beforeend", GO);
      // What is for the table or the picture at the caret is the nearest.
      return [...tabs.filter((t) => t.isPassing).map((t) => t.row), ...firstRows(), title, ...tabs.filter((t) => !t.isPassing).map((t) => t.row)];
    };
    const none = el("div", "cw-tb-none");
    none.textContent = say("touch.noToolHasThisName");
    const fill = (): void => {
      const text = search.value.trim();
      const rows = text ? searched(text) : deps.role() === "read" ? readerRows() : all();
      list.replaceChildren(...(rows.length > 0 ? rows : [none]));
      list.scrollTop = 0;
    };
    search.addEventListener("input", fill);
    search.addEventListener("keydown", (e) => {
      if (e.key === "Enter") list.querySelector<HTMLElement>(".cw-tb-row:not(:disabled)")?.click();
    });
    search.hidden = deps.role() === "read";
    if (search.hidden) headWith(say("common.more"), false);
    fill();
    list.hidden = false;
    bodies.hidden = true;
    show(by, false);
  };
  /** The header has a button for it as well, so a host that takes the one in the ribbon out doesn't close it. */
  const canReview = (): boolean => !!deps.item(REVIEW) || isOffered(deps.review);
  const reviewRow = (): HTMLElement => row(say("touch.commentsAndSuggestions"), COMMENTS, () => (leave(), deps.toggleReview()));
  /** Closes the sheet for something that opens over the pages, without the keyboard. */
  const leave = (): void => {
    owesKeyboard = false;
    close();
  };
  const firstRows = (): HTMLElement[] => {
    const isWriter = deps.role() === "write";
    const pinned = pinnedTool();
    const offered = deps.items();
    const formats = DOWNLOADS.filter(([id]) => offered.some((i) => i.id.startsWith(id) && isShown(i.el))).map(([, name]) => name || say("touch.webPage"));
    const modes = el("label", "cw-tb-row");
    const name = el("span", "");
    name.textContent = say("touch.mode");
    modes.append(name, deps.modes);
    const out = [
      ...(isShown(deps.save) ? [row(say("common.save"), ICONS.save, () => (close(), deps.save.click()), deps.identity.querySelector(".cw-save-text")?.textContent ?? "")] : []),
      ...(formats.length > 0 ? [row(say("touch.download"), svg('<path d="M12 4v11m-5-4.5 5 4.5 5-4.500M5 20h14"/>'), () => showGroup("file", "file.export"), formats.join(", "))] : []),
      ...(pinned ? [row(nameOf(pinned), iconOf(pinned), () => (close(), press(pinned)))] : []),
      ...(canReview() ? [reviewRow()] : []),
      ...deps.others.filter((o) => isOffered(o.el)).map((o) => row(o.label, ICONS.pageSetup ?? "", () => (leave(), press(o.el)))),
      ...(isWriter && deps.modes.options.length > 1 ? [modes] : []),
    ];
    return out;
  };
  /** As in the status bar, for those who have no tab for it. */
  const zoomRow = (): HTMLElement => {
    const r = el("div", "cw-tb-row");
    const [name, now] = [el("span", ""), el("small", "")];
    name.textContent = say("touch.zoom");
    const show = (): void => void (now.textContent = deps.statusbar.querySelector(".sb-zoom")?.textContent ?? "");
    const by = (sign: string, title: string, does: string): HTMLElement => button(sign, title, () => (press(deps.statusbar.querySelector<HTMLElement>(`.${does}`)!), show()));
    now.setAttribute("aria-live", "polite");
    show();
    r.append(name, by(svg('<path d="M5 12h14"/>'), say("touch.zoomOut"), "sb-zoom-out"), now, by(PLUS, say("touch.zoomIn"), "sb-zoom-in"));
    return r;
  };
  const readerRows = (): HTMLElement[] => [
    row(say("common.find"), FIND, () => (leave(), deps.find())),
    row(say("touch.headingsAndPages"), ICONS.outline ?? "", () => (leave(), deps.toggleNavigator())),
    ...(deps.statusbar.style.display === "none" ? [] : [zoomRow(), row(say("touch.wordCount"), "", () => (leave(), press(deps.statusbar.querySelector<HTMLElement>(".sb-words")!)))]),
    ...deps.forReaders.map((b) => row(b.label, b.icon ?? "", () => (leave(), b.run()))),
  ];
  const showGroup = (tab: string, group: string, by: HTMLElement | null = null): void => {
    showTab(tab, by, !!by, !by);
    bodies.querySelector(`[data-ribbon-group="${group}"]`)?.scrollIntoView({ block: "start" });
  };
  // A plain choice is made and the text is seen again. In the lower half several can be made.
  bodies.addEventListener("click", (e) => {
    const b = (e.target as Element).closest("button");
    if (b && !isHalf && !b.querySelector(".caret") && !sheet.hidden) close();
  }, { signal });
  // So is one in a list, such as a font.
  bodies.addEventListener("change", () => !isHalf && close(), { signal });
  root.addEventListener("keydown", (e) => {
    if (e.key !== "Escape" || sheet.hidden || e.defaultPrevented) return;
    e.preventDefault();
    close();
  }, { signal });
  deps.app.addEventListener("pointerdown", () => {
    if (!sheet.hidden) leave();
  }, { capture: true, signal });

  // ---- the bars ------------------------------------------------------------

  let pressed: HTMLElement | null = null;
  const button = (icon: string, name: string, run: (b: HTMLButtonElement) => void): HTMLButtonElement => {
    const b = el("button", "cw-tb-btn");
    b.type = "button";
    b.innerHTML = icon;
    b.title = name;
    b.setAttribute("aria-label", name);
    b.addEventListener("click", () => run(b));
    return b;
  };
  /** The picture of a tool, without the arrow for its list. */
  const iconOf = (tool: HTMLElement): string => {
    const copy = tool.cloneNode(true) as HTMLElement;
    for (const e of copy.querySelectorAll(".caret, .big-cap")) e.remove();
    return copy.innerHTML.trim();
  };
  const nameOf = (tool: HTMLElement): string => shortName(tool.title || tool.getAttribute("aria-label") || tool.textContent || "");
  let mirrors: { b: HTMLButtonElement; of: HTMLButtonElement; was: string }[] = [];
  /** A button that does what one of the ribbon does, and looks like it. */
  const mirror = (of: HTMLElement | null, opts: { opens?: boolean; icon?: string } = {}): HTMLButtonElement[] => {
    if (!of) return [];
    const id = of === deps.undo ? "undo" : of === deps.redo ? "redo" : of.dataset["ribbonItem"] ?? of.closest<HTMLElement>("[data-ribbon-item]")?.dataset["ribbonItem"] ?? "";
    const parts = of instanceof HTMLButtonElement ? [of] : [...of.querySelectorAll("button")];
    const face = parts[0];
    if (!face) return [];
    const b = button(opts.icon ?? "", nameOf(face), () => {
      pressed = b;
      press(opts.opens ? parts.at(-1)! : face);
    });
    b.dataset["tool"] = id;
    if (face.classList.contains("rib-swatch")) b.classList.add("cw-tb-swatch");
    mirrors.push({ b, of: face, was: opts.icon === undefined ? "" : "fixed" });
    return [b];
  };
  const chips: (() => boolean)[] = [];
  const chip = (name: string, now: () => string, run: (b: HTMLButtonElement) => void, tool = ""): HTMLButtonElement => {
    const b = button("<span></span>", name, run);
    b.dataset["tool"] = tool;
    b.classList.add("cw-tb-chip");
    b.setAttribute("aria-haspopup", "menu");
    chips.push(() => {
      const text = now();
      if (b.firstElementChild!.textContent === text) return false;
      b.firstElementChild!.textContent = text;
      b.setAttribute("aria-label", `${name}: ${text}`);
      return true;
    });
    return b;
  };
  /** As in the ribbon: who reads has none, and who comments not all of its tabs. */
  const pinnedTool = (): HTMLElement | null => (deps.pinned && deps.role() !== "read" && (deps.role() === "write" || deps.tabs().some((t) => t.id === deps.tabOf(deps.pinned!))) ? deps.item(deps.pinned) : null);
  const separator = (): HTMLElement => el("span", "cw-tb-sep");
  const space = (): HTMLElement => el("span", "cw-tb-space");

  const styleChip = (): HTMLElement[] =>
    deps.item("home.styles.gallery")
      ? [chip(say("touch.style"), () => deps.styles().find((s) => s.isCurrent)?.name ?? say("touch.style"), (b) => deps.openMenu(b, deps.styles().map((s) => ({ kind: "item", label: s.name, onClick: s.apply, ...(s.isCurrent ? { shortcut: "✓" } : {}) }))))]
      : [];
  const fontChips = (): HTMLElement[] => {
    const [font, size] = [deps.item(`${FONT}font-family`) as HTMLSelectElement | null, deps.item(`${FONT}font-size`)];
    const choose = (o: HTMLOptionElement): void => {
      font!.value = o.value;
      font!.dispatchEvent(new Event("change", { bubbles: true }));
    };
    return [
      ...(font ? [chip(say("common.font"), () => font.selectedOptions[0]?.textContent?.replace(/ \(.*\)$/, "") ?? say("common.font"), (b) => deps.openMenu(b, [...font.options].map((o) => ({ kind: "item", label: o.textContent ?? "", onClick: () => choose(o), ...(o.selected ? { shortcut: "✓" } : {}) }))), "font-family")] : []),
      ...(size ? [chip(say("touch.fontSize"), () => size.querySelector("input")?.value ?? "", (b) => {
        pressed = b;
        const list = size.querySelector("button");
        if (list) press(list);
      }, "font-size")] : []),
    ];
  };
  const has = (tab: string): boolean => deps.tabs().some((t) => t.id === tab);
  const insert = (): HTMLElement[] => (has("insert") ? [opener(PLUS, say("touch.insertTab"), (b) => showTab("insert", b, true, false))] : []);
  const letters = (): HTMLElement[] => (has("home") ? [opener('<span style="font-weight:600;font-size:17px">Aa</span>', say("touch.fontAndParagraph"), (b) => showGroup("home", "home.font", b), "cw-tb-main")] : []);
  const opener = (icon: string, name: string, run: (b: HTMLButtonElement) => void, cls = ""): HTMLButtonElement => {
    const b = button(icon, name, () => (openedBy === b ? close() : run(b)));
    if (cls) b.classList.add(cls);
    b.setAttribute("aria-haspopup", "dialog");
    b.setAttribute("aria-expanded", "false");
    return b;
  };
  const more = (): HTMLButtonElement =>
opener(MORE, say("touch.allTools"), (b) => showAll(b));
  const find = (): HTMLButtonElement[] => (deps.role() !== "write" || deps.item("home.editing.find-replace") ? [button(FIND, say("common.find"), () => (leave(), deps.find()))] : []);

  const startWriting = (): void => {
    if (deps.role() !== "write" || deps.isViewing()) return;
    if (isWriting) return deps.onWriting(true); // it was opened to write
    isWriting = true;
    deps.setKeyboard(true); // in the tap itself: later a phone doesn't open it
    deps.focus();
    deps.keepCaretSeen(() => render());
    deps.onWriting(true);
  };
  const stopWriting = (): void => {
    isWriting = false;
    deps.onWriting(false); // as long as the caret is there: where it is, one goes on reading
    leave();
    deps.setKeyboard(false);
    active()?.blur();
    render();
  };

  /** `isTurned`: nothing else is new, so that what is open stays. */
  const render = (isTurned = false): void => {
    const opener = isTurned && !sheet.hidden ? openedBy?.getAttribute("aria-label") : null;
    if (!opener) close();
    const role = deps.role();
    const isEditing = role === "write" && !deps.isViewing();
    const before = layout;
    layout = touchLayoutOf(root);
    // A tablet has no state of its own for writing. Made narrow, or folded up, it goes on with what somebody does.
    if (before === "tablet" && layout !== "tablet") isWriting = isEditing && deps.app.contains(active());
    root.dataset["cwBar"] = layout;
    // A tablet has room for everything, and its keyboard comes with a tap.
    deps.setKeyboard(isEditing ? layout === "tablet" || isWriting : false);
    mirrors = [];
    chips.length = 0;
    const isOpen = isEditing && isWriting && layout !== "tablet";
    const undoRedo = (): HTMLElement[] => [...mirror(deps.undo), ...mirror(deps.redo)];
    const tool = (id: string, opts?: { opens?: boolean }): HTMLElement[] => mirror(deps.item(id), opts);
    const colour = (): HTMLElement[] => tool(`${FONT}font-colour`, { opens: true });
    const pin = (): HTMLElement[] => mirror(pinnedTool());
    const role_ = (text: string): HTMLElement => {
      const s = el("span", "cw-tb-role");
      s.innerHTML = LOCK;
      s.append(text);
      return s;
    };
    let [above, below]: [HTMLElement[], HTMLElement[]] = [[], []];
    if (role === "none") above = [];
    else if (role !== "write") {
      const comments = role === "comment" && canReview() ? [button(COMMENTS, say("touch.comments"), () => (leave(), deps.toggleReview()))] : [];
      above = [role_(role === "comment" ? say("touch.youCanComment") : say("touch.youCanRead")), deps.identity, space(), ...pin(), ...find(), ...comments, more()];
    } else if (layout === "tablet" && isEditing) {
      above = [...undoRedo(), separator(), ...styleChip(), ...fontChips(), separator(), ...["bold", "italic", "underline"].flatMap((id) => tool(FONT + id)), ...colour(), separator(), ...tool(`${PARA}bulleted-list`), ...tool(`${PARA}numbered-list`), separator(), ...insert(), space(), deps.identity, ...pin(), ...find(), more()];
    } else if (!isOpen) {
      const pencil = isEditing ? [button(PENCIL, say("common.edit"), startWriting)] : [];
      pencil[0]?.classList.add("cw-tb-main");
      above = [...(isEditing ? undoRedo() : []), deps.identity, ...pin(), ...find(), ...pencil, more()];
    } else {
      const [done, away] = [button(DONE, say("common.done"), stopWriting), button(KEYS_AWAY, say("touch.hideTheKeyboard"), stopWriting)];
      done.classList.add("cw-tb-main");
      if (layout === "phone") {
        above = [done, ...undoRedo(), deps.identity, space(), ...pin(), ...find(), more()];
        below = [...styleChip(), ...tool(`${FONT}bold`), ...tool(`${FONT}italic`), ...colour(), ...tool(`${PARA}bulleted-list`), ...insert(), ...letters()];
      } else {
        below = [...mirror(deps.undo), ...styleChip(), ...["bold", "italic", "underline"].flatMap((id) => tool(FONT + id)), ...colour(), ...tool(`${PARA}bulleted-list`), ...tool(`${PARA}numbered-list`), ...tool("insert.illustrations.insert-image-from-your-device"), ...mirror(deps.item("review.comments.new-comment"), { icon: COMMENTS }), ...insert(), ...pin(), more(), ...letters(), deps.identity, away];
      }
    }
    top.hidden = above.length === 0;
    low.hidden = below.length === 0;
    for (const bar of [top, low]) bar.classList.toggle("cw-tb-writing", isOpen || role !== "write" || layout === "tablet");
    top.replaceChildren(...above);
    low.replaceChildren(...below);
    openedBy = null;
    if (opener) show([...root.querySelectorAll<HTMLElement>(".cw-tb-btn[aria-expanded]")].find((b) => b.getAttribute("aria-label") === opener) ?? null, isHalf);
    sync();
    for (const bar of [top, low]) fit(bar);
    place();
    if (!isOpen || (before === "tablet" && layout !== before) || wasOpen === false) deps.onWriting(isOpen);
    wasOpen = isOpen || deps.role() !== "write" || !deps.isViewing() ? undefined : false;
  };
  /** What a narrow one leaves to "...": the last of these first. */
  const DISPENSABLE = ["insert-image", "numbered-list", "underline", "new-comment", "redo", "font-size", "font-family", "bulleted-list", "undo"];
  const fit = (bar: HTMLElement): void => {
    if (!bar.clientWidth) return; // not there: measured once it is
    const isTooWide = (): boolean => bar.scrollWidth > bar.clientWidth;
    bar.classList.remove("cw-tb-tight");
    for (const b of bar.querySelectorAll(".cw-tb-out")) b.classList.remove("cw-tb-out");
    bar.classList.toggle("cw-tb-tight", isTooWide());
    for (const name of DISPENSABLE) {
      if (!isTooWide()) return;
      for (const b of bar.querySelectorAll<HTMLElement>(".cw-tb-btn")) if (b.dataset["tool"]?.includes(name)) b.classList.add("cw-tb-out");
    }
  };

  const sync = (): void => {
    for (const m of mirrors) {
      m.b.disabled = m.of.disabled;
      const isOn = m.of.classList.contains("active");
      m.b.classList.toggle("on", isOn);
      if (isOn || m.b.hasAttribute("aria-pressed")) m.b.setAttribute("aria-pressed", String(isOn));
      if (m.was === "fixed" || m.was === m.of.innerHTML) continue;
      m.was = m.of.innerHTML;
      m.b.innerHTML = iconOf(m.of);
    }
    // A longer name may take the room of something else.
    if (chips.map((update) => update()).includes(true)) for (const bar of [top, low]) fit(bar);
  };

  // ---- its place, and the keyboard's --------------------------------------

  /** As tall as its document, it can't become less tall. Found out when it matters, and again when its size changes. */
  let isGrowing: boolean | null = null;
  const pad = (top: number, bottom: number): void => void Object.assign(root.style, { paddingTop: top ? `${top}px` : "", paddingBottom: bottom ? `${bottom}px` : "" });
  /** Where what is seen was then, and the page. */
  let placedFor: number[] = [];
  const place = (): void => {
    const seen = seenOfWindow();
    placedFor = [seen.top, seen.bottom, zeroOfFixed()];
    const [v, height] = [window.visualViewport, document.documentElement.clientHeight];
    // Zooming the page with two fingers makes the seen part smaller as well. With keys of its own a phone
    // only shows a strip, and then it is sure that somebody writes.
    const isCovered = !!v && v.scale < 1.01 && height - (seen.bottom - seen.top) > (root.contains(active()) ? 30 : 100);
    const box = root.getBoundingClientRect();
    const away = isCovered ? unseen(box, seen) : { top: 0, bottom: 0 };
    root.style.boxSizing = "border-box";
    const canScroll = deps.app.scrollHeight > deps.app.clientHeight + 1;
    if (isGrowing === null && !canScroll && (away.top || away.bottom)) {
      pad(0, 0);
      const { height: before } = root.getBoundingClientRect();
      pad(away.top, away.bottom);
      isGrowing = root.getBoundingClientRect().height > before + 1;
    }
    // Then the bars go to where one looks.
    const isTall = !canScroll && (isGrowing ?? box.height > height);
    if (isTall) pad(0, 0);
    else pad(away.top, away.bottom);
    const at = isTall ? root.getBoundingClientRect() : box;
    const most = Math.max(0, at.height - 100);
    const [up, down] = isTall ? [Math.min(most, Math.max(0, seen.top - at.top)), Math.min(most, Math.max(0, at.bottom - seen.bottom))] : [0, 0];
    top.style.transform = up ? `translateY(${up}px)` : "";
    low.style.transform = isFramed ? top.style.transform : down ? `translateY(${-down}px)` : "";
    // And so does what opens between them.
    const room = isTall ? roomNow() : null;
    const pages = workarea.getBoundingClientRect();
    const least = Math.max(0, pages.height - 120);
    const [above, below] = room ? [Math.min(least, Math.max(0, room.top - pages.top)), Math.min(least, Math.max(0, pages.bottom - room.bottom))] : [0, 0];
    for (const [name, px] of [["--cw-tb-above", above], ["--cw-tb-below", below]] as const) {
      if (px) workarea.style.setProperty(name, `${Math.round(px)}px`);
      else workarea.style.removeProperty(name);
    }
    deps.onPlaced();
  };
  const roomNow = (): { top: number; bottom: number } => {
    const seen = seenOfWindow();
    const under = [top, low].filter((b) => b.offsetHeight && (b === top || isFramed)).map((b) => b.getBoundingClientRect().bottom);
    return { top: Math.max(seen.top, ...under), bottom: !low.offsetHeight || isFramed ? seen.bottom : Math.min(seen.bottom, low.getBoundingClientRect().top) };
  };
  const placeSoon = (): void => {
    // An iPhone moves the page for the keyboard, and back: a frame later the bars would be seen elsewhere first.
    const { top, bottom } = seenOfWindow();
    if ([top, bottom, zeroOfFixed()].some((y, i) => Math.abs(y - (placedFor[i] ?? y)) >= 1)) place();
    else requestAnimationFrame(() => signal.aborted || place());
  };
  window.visualViewport?.addEventListener("scroll", placeSoon, { signal });
  for (const e of [window, ...shadowsAround(root)]) e.addEventListener("scroll", placeSoon, { capture: true, passive: true, signal });
  const onSize = (): void => {
    if (signal.aborted) return;
    if (touchLayoutOf(root) !== layout) return render(true);
    for (const bar of [top, low]) fit(bar);
    if (isGrowing === null) return;
    isGrowing = null;
    place();
  };
  // In the next frame: another size in answer to one is an error in the same moment, which the page is told of.
  const sizes = new ResizeObserver(() => void requestAnimationFrame(onSize));
  for (const e of [root, top, low]) sizes.observe(e);

  // Which page it is, while it moves.
  let pillTimer: ReturnType<typeof setTimeout> | undefined;
  /** A finger moves it, or has given it a push. When the keyboard opens, or a caret comes into view, the text beside it matters more. */
  let isPushed = false;
  const notPushed = (): void => void (isPushed = false);
  deps.app.addEventListener("touchstart", notPushed, { capture: true, passive: true, signal });
  deps.app.addEventListener("touchmove", () => void (isPushed = true), { capture: true, passive: true, signal });
  window.visualViewport?.addEventListener("resize", notPushed, { signal });
  deps.app.addEventListener("beforeinput", notPushed, { capture: true, signal });
  deps.app.addEventListener("scroll", () => {
    if (!isPushed) return;
    const [page, zoom] = [".sb-item", ".sb-zoom"].map((s) => deps.statusbar.querySelector(s)?.textContent ?? "");
    pill.textContent = [page, zoom].filter(Boolean).join(" · ");
    pill.classList.add("shown");
    clearTimeout(pillTimer);
    pillTimer = setTimeout(() => {
      pill.classList.remove("shown");
      isPushed = false;
    }, 900);
  }, { passive: true, signal });

  // A tap in the text reads on. The second one right after it writes, as does one in an empty document.
  let last = { at: -Infinity, x: 0, y: 0 };
  deps.app.addEventListener("click", (e) => {
    // Counted here: Safari calls each tap the first one.
    const isSecond = e.timeStamp - last.at < 450 && Math.hypot(e.clientX - last.x, e.clientY - last.y) < 30;
    last = { at: e.timeStamp, x: e.clientX, y: e.clientY };
    if (layout === "tablet") return;
    if (isSecond || deps.isEmpty()) startWriting();
    else if (isWriting) startWriting();
  }, { signal });

  root.classList.add("cw-touched");
  render();
  signal.addEventListener("abort", () => {
    clearTimeout(pillTimer);
    sizes.disconnect();
  }, { once: true });

  return {
    render: () => render(),
    focus: () => root.querySelector<HTMLElement>(".cw-tb:not([hidden]) .cw-tb-btn:not(:disabled, .cw-tb-out)")?.focus(),
    sync,
    place,
    standIn: () => (pressed?.isConnected ? pressed : null),
    chosen: () => {
      if (!isHalf) close();
    },
    isWriting: () => isWriting,
    isInTheWay: () => owesKeyboard && !sheet.hidden,
    room: roomNow,
    roomAnew: () => (place(), roomNow()),
  };
}
