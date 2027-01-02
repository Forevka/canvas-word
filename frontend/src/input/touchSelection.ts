// Selecting with a finger. Holding a word selects it, two handles change where the selection ends,
// and a menu at the text cuts, copies and pastes. A canvas has none of what a phone's browser
// brings for text, so all of it is made here. A tap (which arrives as a mouse click) and a drag
// that scrolls stay what they were.
//
// Loaded only where the main pointer is a finger. A computer with a touch screen keeps its mouse's
// ways. What has to hold, and what only a real phone can show: docs/MOBILE.md.
import type { DocPosition, DocSelection } from "@cw/shared";
import type { CellHit } from "../layout/geometry";
import type { CellSelection } from "../editor/state";
import { isWithin, scrollAlong, seenOf, shadowsAround } from "../paint/intoView";
import { putAbove, zeroOf } from "../ui/aboveHost";
import { injectCssOnce } from "../ui/styles";
import { say } from "../texts/en/canvas";

/** How long a finger rests until it counts as holding, as on phones themselves. */
export const HOLD_MS = 500;
/** How far it may move meanwhile. */
const STILL_PX = 10;
/** A finger this near to the edge scrolls. */
const EDGE_PX = 44;

/** What a finger was held on, or tapped. */
export type Held = "text" | "caret" | "object";

export interface TouchMenuItem {
  id: string;
  label: string;
  /** innerHTML instead of the label, which is then its name. */
  icon?: string | undefined;
  /** "...", which stays when there is no room. */
  isMore?: boolean;
  /** `rest`: what the menu had no room for. Only the last one, "...", gets any. */
  run(rest: TouchMenuItem[]): void;
}

/** A place in the window. */
export interface Place {
  left: number;
  top: number;
  right: number;
  bottom: number;
}

export interface TouchSelectionDeps {
  container: HTMLElement;
  getSelection(): DocSelection | null;
  setSelection(sel: DocSelection): void;
  getCells(): CellSelection | null;
  setCells(cells: CellSelection | null): void;
  hasObject(): boolean;
  /** Takes what is under a held finger: selects the word, puts the caret there, or selects the
   *  picture. `isNewWord`: it can be selected on from there. Null if there is nothing of the kind. */
  hold(x: number, y: number): { on: Held; isNewWord?: boolean } | null;
  /** The place in the text nearest to a point. */
  positionAt(x: number, y: number): DocPosition | null;
  wordAt(pos: DocPosition): DocSelection | null;
  compare(a: DocPosition, b: DocPosition): number;
  /** The table cell at a point. */
  cellAt(x: number, y: number): CellHit | null;
  /** The table cell with a place in the text. */
  cellOf(pos: DocPosition): CellHit | null;
  /** The first and the last line of what is selected, and the box around an object. */
  ends(): { start: Place; end: Place } | null;
  /** What the menu offers now. */
  items(held: Held): TouchMenuItem[];
  /** What opens the rest, where there is more than has room. */
  more(held: Held): TouchMenuItem;
  /** Takes the word that the keyboard is still composing. */
  settle(): void;
  /** Puts the keyboard to the text. */
  focus(): void;
  /** How often a tap or a click has put the caret somewhere. */
  taps(): number;
  /** The menu came or went. */
  onMenu(): void;
}

export interface TouchSelection {
  /** After the selection, the text or the zoom changed. */
  update(): void;
  /** Is a finger being held, or on a handle? What it ends with isn't a tap. */
  isBusy(): boolean;
  /** Was it a finger that touched the document last? */
  isByFinger(): boolean;
  isMenuShown(): boolean;
  /** Shows the menu, and handles for text, for what was selected in another way. */
  offer(held: Held): void;
  hideMenu(): void;
  destroy(): void;
}

const CSS = `
.cw-touch-menu{position:fixed;display:none;z-index:42;box-sizing:border-box;border-radius:12px;overflow:hidden;
  background:var(--cw-touch-menu-bg,#202124);color:var(--cw-touch-menu-fg,#fff);
  box-shadow:0 4px 18px rgba(0,0,0,.32);user-select:none;-webkit-user-select:none;-webkit-touch-callout:none;touch-action:manipulation;}
.cw-touch-menu button{box-sizing:border-box;flex:0 0 auto;min-width:44px;height:44px;padding:0 13px;border:0;margin:0;background:transparent;color:inherit;
  font:15px system-ui,-apple-system,"Segoe UI",Roboto,Arial,sans-serif;white-space:nowrap;display:inline-flex;align-items:center;justify-content:center;
  -webkit-tap-highlight-color:transparent;}
.cw-touch-menu button+button{border-left:1px solid rgba(128,128,128,.45);}
.cw-touch-menu button:active{background:rgba(128,128,128,.4);}
.cw-touch-menu button[hidden]{display:none;}
.cw-touch-menu svg{width:20px;height:20px;}`;

const HANDLE = 44;
const KNOB = 16;

/** Where the menu goes: over the text, under it if there is no room, or else beside the end that is seen, clear of its handle. */
export function placeMenu(size: { width: number; height: number }, start: Place, end: Place, seen: Place): { left: number; top: number } | null {
  if (end.bottom < seen.top || start.top > seen.bottom) return null;
  const [above, below] = [start.top - KNOB - 10 - size.height, end.bottom + KNOB + 10];
  const fits = (top: number): boolean => top >= seen.top + 4 && top + size.height <= seen.bottom - 4;
  const top = [above, below, end.top - 10 - size.height, start.bottom + 10].find(fits) ?? Math.max(seen.top + 8, (seen.top + seen.bottom - size.height) / 2);
  const middle = (Math.max(start.left, seen.left) + Math.min(start.right, seen.right)) / 2;
  const left = Math.max(seen.left + 6, Math.min(middle - size.width / 2, seen.right - size.width - 6));
  return { left: Math.round(left), top: Math.round(top) };
}

/** From one edge of what stays selected to `at`, whichever way that is. */
export function reachTo(from: { start: DocPosition; end: DocPosition }, at: { start: DocPosition; end: DocPosition }, compare: (a: DocPosition, b: DocPosition) => number): DocSelection {
  return compare(at.start, from.start) < 0 ? { anchor: from.end, focus: at.start } : { anchor: from.start, focus: compare(at.end, from.end) > 0 ? at.end : from.end };
}

/** How far to scroll in a 60th of a second for a finger at `at` between two edges. */
export function edgeSpeed(at: number, from: number, to: number): number {
  const edge = Math.min(EDGE_PX, (to - from) / 5);
  const over = at < from + edge ? at - from - edge : at > to - edge ? at - to + edge : 0;
  return Math.sign(over) * Math.min(16, Math.ceil(Math.abs(over) / 4));
}

export function createTouchSelection(deps: TouchSelectionDeps): TouchSelection {
  const { container } = deps;
  injectCssOnce("cw-touch-selection", CSS);
  const life = new AbortController();
  const { signal } = life;
  // An iPhone's own answer to holding would come on top: a menu, a magnifier, a selection of its
  // own. The field that takes the keys says for itself that it can be written in.
  const OWN = ["-webkit-touch-callout", "-webkit-user-select"];
  const before = OWN.map((name) => container.style.getPropertyValue(name));
  for (const name of OWN) container.style.setProperty(name, "none");

  let isFinger = false;
  /** The last tap was in the text, and not on something else of the page, whose keys aren't ours. */
  let isLastHere = false;
  /** The selection was made by finger, and has handles. */
  let hasHandles = false;
  /** What the menu is for, also while it is hidden because something moves. */
  let menuFor: Held | null = null;
  let caretWas: DocPosition | null = null;
  let isShown = false;
  let touching = 0;
  let scrolls: ReturnType<typeof setTimeout> | undefined;

  const same = (a: DocPosition | null | undefined, b: DocPosition | null | undefined): boolean => !!a && !!b && a.blockId === b.blockId && a.offset === b.offset;
  const isRange = (): boolean => {
    const sel = deps.getSelection();
    return !!deps.getCells() || (!!sel && !same(sel.anchor, sel.focus));
  };

  // ---- the handles ---------------------------------------------------------

  const makeHandle = (which: "start" | "end"): HTMLElement => {
    const el = document.createElement("div");
    el.className = `cw-touch-handle cw-touch-handle-${which}`;
    el.setAttribute("aria-hidden", "true"); // a screen reader selects by its own gestures
    // Here and not in a style sheet, which wouldn't reach into a web component.
    el.style.cssText = `position:absolute;display:none;z-index:6;width:${HANDLE}px;height:${HANDLE}px;touch-action:none;-webkit-tap-highlight-color:transparent;`;
    const colour = "background:var(--cw-touch-accent,#1a73e8);";
    const [stem, knob] = [document.createElement("i"), document.createElement("i")];
    stem.style.cssText = `position:absolute;left:${HANDLE / 2 - 1}px;width:2px;${colour}`;
    knob.style.cssText = `position:absolute;left:${(HANDLE - KNOB) / 2}px;width:${KNOB}px;height:${KNOB}px;border-radius:50%;${colour}`;
    el.append(stem, knob);
    container.appendChild(el);
    return el;
  };
  const handles = { start: makeHandle("start"), end: makeHandle("end") };

  const placeHandles = (all = deps.ends()): void => {
    const ends = hasHandles ? all : null;
    const box = ends && container.getBoundingClientRect();
    for (const which of ["start", "end"] as const) {
      const el = handles[which];
      const line = ends?.[which];
      el.style.display = line ? "block" : "none";
      if (!line || !box) continue;
      // Above the first line and below the last, so that a short word isn't covered by both.
      const height = line.bottom - line.top;
      const over = which === "start" ? KNOB - 2 : 0;
      const top = which === "start" ? line.top - HANDLE + Math.min(height, HANDLE - KNOB - 8) : line.bottom - Math.min(height, HANDLE - KNOB - 8);
      const x = which === "start" ? line.left : line.right;
      el.style.left = `${x - box.left - container.clientLeft + container.scrollLeft - HANDLE / 2}px`;
      el.style.top = `${top - box.top - container.clientTop + container.scrollTop}px`;
      const [stem, knob] = el.children as unknown as [HTMLElement, HTMLElement];
      stem.style.top = `${line.top - top}px`;
      stem.style.height = `${height}px`;
      knob.style.top = `${(which === "start" ? line.top - over : line.bottom - 2) - top}px`;
    }
  };

  // ---- the menu ------------------------------------------------------------

  const menu = document.createElement("div");
  menu.className = "cw-touch-menu";
  menu.setAttribute("role", "toolbar");
  menu.setAttribute("aria-label", say("canvas.selectedText"));
  // The keyboard and the selection stay with the text.
  for (const type of ["mousedown", "contextmenu"]) menu.addEventListener(type, (e) => e.preventDefault());
  putAbove(menu, container, 42);

  const showMenu = (isWanted: boolean): void => {
    if (isShown === isWanted) return;
    isShown = isWanted;
    menu.style.display = isWanted ? "flex" : "none";
    deps.onMenu();
  };
  const isMoving = (): boolean => scrolls !== undefined || touching > 1 || !!finger?.isHeld || !!drag;

  const placeTheMenu = (all = menuFor && deps.ends()): void => {
    const ends = menuFor && !isMoving() ? all : null;
    const items = ends ? deps.items(menuFor!) : [];
    if (!ends || items.length === 0) return showMenu(false);
    const isInList = items.some((i) => i.isMore);
    if (!isInList) items.push(deps.more(menuFor!));
    const name = items.map((i) => `${i.id}\n${i.label}`).join("\n");
    if (menu.dataset["items"] !== name) {
      menu.dataset["items"] = name;
      menu.replaceChildren(
        ...items.map(({ id, label, icon }) => {
          const b = document.createElement("button");
          b.type = "button";
          b.tabIndex = -1;
          b.dataset["item"] = id;
          if (icon) b.innerHTML = icon;
          else b.textContent = label;
          b.setAttribute("aria-label", label);
          return b;
        }),
      );
    }
    current = items;
    const seen = seenOf(container);
    if (!isShown) putAbove(menu, container, 42);
    menu.style.display = "flex";
    menu.style.left = menu.style.top = "0";
    // What has no room is behind "...", which stays.
    const buttons = [...menu.children] as HTMLElement[];
    const more = buttons[items.findIndex((i) => i.isMore)]!;
    for (const b of buttons) b.hidden = false;
    more.hidden = !isInList;
    const isTooWide = (): boolean => menu.offsetWidth > seen.right - seen.left - 12;
    if (isTooWide()) more.hidden = false;
    for (let i = buttons.length - 1; i > 0 && isTooWide(); i--) if (buttons[i] !== more) buttons[i]!.hidden = true;
    const at = placeMenu({ width: menu.offsetWidth, height: menu.offsetHeight }, ends.start, ends.end, seen);
    if (!at) {
      menu.style.display = "none";
      return showMenu(false);
    }
    const zero = zeroOf(menu);
    menu.style.left = `${at.left - zero.left}px`;
    menu.style.top = `${at.top - zero.top}px`;
    showMenu(true);
  };
  let current: TouchMenuItem[] = [];
  menu.addEventListener("click", (e) => {
    // By its place: a host's own button may have a name that is also one of ours.
    const item = current[[...menu.children].indexOf((e.target as Element).closest("[data-item]")!)];
    if (!item) return;
    const rest = current.filter((_, i) => (menu.children[i] as HTMLElement).hidden && !current[i]!.isMore);
    hideMenu();
    item.run(rest);
  });

  const hideMenu = (): void => {
    menuFor = null;
    showMenu(false);
  };
  const offer = (held: Held): void => {
    menuFor = held;
    caretWas = deps.getSelection()?.focus ?? null;
    hasHandles = held === "text";
    update();
  };

  let hadAny = false;
  const update = (): void => {
    if (!hasHandles && !menuFor && !hadAny) return;
    if (hasHandles && !isRange()) hasHandles = false;
    if (menuFor === "text" && !isRange()) menuFor = null;
    if (menuFor === "object" && !deps.hasObject()) menuFor = null;
    if (menuFor === "caret" && (isRange() || !same(deps.getSelection()?.focus, caretWas))) menuFor = null;
    hadAny = hasHandles || !!menuFor;
    const ends = hadAny ? deps.ends() : null;
    placeHandles(ends);
    placeTheMenu(ends);
  };

  // ---- moving an end of the selection --------------------------------------

  /** What stays selected, whatever the finger does. Asked anew for each move: somebody else's edit
   *  can have moved it meanwhile, and the editor moves its selection along. */
  const fixedNow = (isCells: boolean, byWord: boolean): { start: DocPosition; end: DocPosition; cell: CellHit | null } | null => {
    const [sel, cells] = [deps.getSelection(), deps.getCells()];
    if (!sel || (isCells && !cells)) return null;
    const { anchor, focus } = sel;
    // The word ends at the anchor if the selection goes back from there.
    const isBack = deps.compare(focus, anchor) < 0;
    const word = byWord ? deps.wordAt(isBack ? { ...anchor, offset: Math.max(0, anchor.offset - 1) } : anchor) : null;
    return { start: word?.anchor ?? anchor, end: word?.focus ?? anchor, cell: isCells && cells ? { tableId: cells.tableId, ...cells.anchor } : deps.cellOf(anchor) };
  };

  /** Selects from what stays to a point. */
  const reach = (x: number, y: number, isCells: boolean, byWord: boolean): void => {
    const fixed = fixedNow(isCells, byWord);
    if (!fixed) return;
    const cell = fixed.cell && deps.cellAt(x, y);
    if (cell && fixed.cell && cell.tableId === fixed.cell.tableId && (isCells || cell.row !== fixed.cell.row || cell.col !== fixed.cell.col)) {
      const [anchor, focus] = [fixed.cell, cell].map(({ row, col }) => ({ row, col })) as [CellSelection["anchor"], CellSelection["focus"]];
      const now = deps.getCells();
      if (now?.tableId !== cell.tableId || now.anchor.row !== anchor.row || now.anchor.col !== anchor.col || now.focus.row !== focus.row || now.focus.col !== focus.col) deps.setCells({ tableId: cell.tableId, anchor, focus });
      return;
    }
    const pos = deps.positionAt(x, y);
    if (!pos) return;
    const word = byWord ? deps.wordAt(pos) : null;
    const next = reachTo(fixed, word ? { start: word.anchor, end: word.focus } : { start: pos, end: pos }, deps.compare);
    const now = deps.getSelection();
    if (same(next.anchor, next.focus) || (!deps.getCells() && same(now?.anchor, next.anchor) && same(now?.focus, next.focus))) return;
    deps.setSelection(next);
  };

  let edgeRaf = 0;
  /** Goes on scrolling while the finger rests at an edge, and `then` selects up to it. */
  const scrollAtEdge = (x: number, y: number, then: () => void, since = performance.now()): void => {
    cancelAnimationFrame(edgeRaf);
    const seen = seenOf(container);
    const speed = [edgeSpeed(x, seen.left, seen.right), edgeSpeed(y, seen.top, seen.bottom)] as const;
    if (!speed[0] && !speed[1]) return;
    edgeRaf = requestAnimationFrame((now) => {
      // As fast on a screen with 120 frames a second, and where one takes long.
      const [dx, dy] = speed.map((s) => Math.sign(s) * Math.ceil((Math.abs(s) * Math.max(4, Math.min(100, now - since))) / 16.7)) as [number, number];
      const before = container.scrollLeft;
      if (dx && container.scrollWidth > container.clientWidth) container.scrollBy({ left: dx, behavior: "instant" });
      const isMoved = (dy !== 0 && scrollAlong(container, dy)) || container.scrollLeft !== before;
      if (!isMoved) return;
      then();
      scrollAtEdge(x, y, then, now);
    });
  };

  // ---- a finger on the text ------------------------------------------------

  interface Finger {
    id: number;
    x: number;
    y: number;
    timer: ReturnType<typeof setTimeout>;
    isHeld: boolean;
    /** What it was held on, to select on from there. */
    from: "word" | "caret" | null;
    before: DocPosition | null;
    hadMenu: Held | null;
    end: AbortController;
  }
  let finger: Finger | null = null;
  /** The tap that a click will follow. */
  let tap: { before: DocPosition | null; hadMenu: Held | null; at: number; taps: number } | null = null;

  const endFinger = (): void => {
    if (!finger) return;
    clearTimeout(finger.timer);
    finger.end.abort();
    cancelAnimationFrame(edgeRaf);
    finger = null;
  };

  /** It was neither a tap nor held, so what was selected is as before, and the menu for it comes back. */
  const letGo = (): void => {
    if (finger && !finger.isHeld && finger.hadMenu) menuFor = finger.hadMenu;
    endFinger();
    if (menuFor) later();
    update();
  };

  const onHold = (): void => {
    if (!finger) return;
    finger.isHeld = true;
    const held = deps.hold(finger.x, finger.y);
    if (!held) return;
    finger.from = held.isNewWord ? "word" : held.on === "caret" ? "caret" : null;
    offer(held.on); // seen when the finger goes
  };

  const moveHeld = (): void => {
    const f = finger;
    if (!f?.from) return;
    if (f.from === "caret") {
      const pos = deps.positionAt(f.x, f.y);
      if (pos) deps.setSelection({ anchor: pos, focus: pos });
      caretWas = deps.getSelection()?.focus ?? null;
      update();
    } else reach(f.x, f.y, false, true);
  };

  const onStart = (ev: TouchEvent): void => {
    isFinger = isLastHere = true;
    touching = ev.touches.length;
    tap = null;
    if (touching > 1) {
      if (drag) {
        endDrag();
        menuFor = "text";
      }
      return letGo();
    }
    const target = ev.target as HTMLElement;
    if (target.closest(".cw-touch-handle")) return;
    endFinger();
    const t = ev.touches[0]!;
    const hadMenu = menuFor;
    hideMenu();
    // Fields, buttons and the handles of pictures have ways of their own.
    const own = target.closest("input, textarea, select, button, a, [role=dialog], .cw-obj-handle");
    if (own && own !== container && container.contains(own)) return; // not a dialog that the whole editor is in
    const end = new AbortController();
    finger = { id: t.identifier, x: t.clientX, y: t.clientY, timer: setTimeout(onHold, HOLD_MS), isHeld: false, from: null, before: isRange() ? null : (deps.getSelection()?.focus ?? null), hadMenu, end };
    const [x, y] = [t.clientX, t.clientY];
    // On what it came down on: that gets all of it, even when it is taken out meanwhile.
    target.addEventListener("touchmove", (e) => {
      const now = [...e.changedTouches].find((c) => c.identifier === finger?.id);
      if (!finger || !now) return;
      const isFar = Math.hypot(now.clientX - x, now.clientY - y) > STILL_PX;
      if (!finger.isHeld) return isFar ? letGo() : undefined;
      if (e.cancelable) e.preventDefault(); // or it scrolls
      if (!isFar && finger.x === x && finger.y === y) return;
      finger.x = now.clientX;
      finger.y = now.clientY;
      moveHeld();
      if (finger?.from) scrollAtEdge(finger.x, finger.y, moveHeld);
    }, { passive: false, signal: end.signal });
    target.addEventListener("touchend", (e) => {
      // A phone that is busy tells us late, of the timer as well.
      if (finger && !finger.isHeld && e.timeStamp - ev.timeStamp > HOLD_MS) onHold();
      const f = finger;
      touching = e.touches.length;
      endFinger();
      if (!f) return;
      if (f.isHeld) {
        if (e.cancelable) e.preventDefault(); // no click after it
        update();
      } else tap = { before: f.before, hadMenu: f.hadMenu, at: Date.now(), taps: deps.taps() };
    }, { passive: false, signal: end.signal });
    target.addEventListener("touchcancel", (e) => {
      touching = e.touches.length;
      letGo();
    }, { signal: end.signal });
  };
  container.addEventListener("touchstart", onStart, { capture: true, passive: true, signal });
  const onLift = (ev: TouchEvent): void => void (touching = ev.touches.length);
  for (const type of ["touchend", "touchcancel"] as const) window.addEventListener(type, onLift, { capture: true, passive: true, signal });

  // After the click has put the caret somewhere, or a double one has selected a word.
  container.addEventListener("click", () => {
    const t = tap;
    tap = null;
    if (!t || Date.now() - t.at > 1000 || deps.hasObject()) return;
    if (deps.taps() === t.taps) return; // on a margin or the line of a table, where no caret goes
    if (isRange()) return offer("text");
    const at = deps.getSelection()?.focus;
    if (same(at, t.before) && t.hadMenu !== "caret") offer("caret");
  }, { signal });

  // ---- a finger on a handle ------------------------------------------------

  let drag: { isCells: boolean; dx: number; dy: number; x: number; y: number } | null = null;
  const endDrag = (): void => {
    cancelAnimationFrame(edgeRaf);
    drag = null;
  };
  const moveDrag = (): void => {
    if (drag) reach(drag.x + drag.dx, drag.y + drag.dy, drag.isCells, false);
  };
  for (const which of ["start", "end"] as const) {
    const el = handles[which];
    // The document must take neither this finger nor its mouse events for a tap.
    for (const type of ["pointerdown", "pointerup"]) el.addEventListener(type, (e) => e.stopPropagation());
    el.addEventListener("touchstart", (e) => {
      if (e.cancelable) e.preventDefault();
      if (e.touches.length > 1) return;
      deps.settle();
      const [t, ends, sel, cells] = [e.touches[0]!, deps.ends(), deps.getSelection(), deps.getCells()];
      if (!ends || !sel) return;
      const other = which === "start" ? "end" : "start";
      // The finger is beside the text, so that one sees it. What counts is as far from it as at the start.
      const inside = which === "start" ? 1 : -1;
      const [atX, atY] = [(which === "start" ? ends.start.left : ends.end.right) + (cells ? 4 * inside : 0), cells ? (which === "start" ? ends.start.top + 4 : ends.end.bottom - 4) : (ends[which].top + ends[which].bottom) / 2];
      const [first, last] = deps.compare(sel.anchor, sel.focus) <= 0 ? [sel.anchor, sel.focus] : [sel.focus, sel.anchor];
      // What stays is the anchor from now on.
      const cornerOf = (which: "start" | "end"): CellHit | null => (which === "start" ? deps.cellAt(ends.start.left + 4, ends.start.top + 4) : deps.cellAt(ends.end.right - 4, ends.end.bottom - 4));
      const [stays, moves] = [cornerOf(other), cornerOf(which)];
      if (cells && stays && moves) deps.setCells({ tableId: cells.tableId, anchor: { row: stays.row, col: stays.col }, focus: { row: moves.row, col: moves.col } });
      else if (!cells) deps.setSelection(other === "start" ? { anchor: first, focus: last } : { anchor: last, focus: first });
      drag = { isCells: !!cells, dx: atX - t.clientX, dy: atY - t.clientY, x: t.clientX, y: t.clientY };
      placeTheMenu(); // away until the finger is
    }, { passive: false, signal });
    el.addEventListener("touchmove", (e) => {
      if (e.cancelable) e.preventDefault();
      const t = e.touches[0];
      if (!drag || !t || (drag.x === t.clientX && drag.y === t.clientY)) return;
      drag.x = t.clientX;
      drag.y = t.clientY;
      moveDrag();
      scrollAtEdge(drag.x, drag.y, moveDrag);
    }, { passive: false, signal });
    for (const type of ["touchend", "touchcancel"] as const) {
      el.addEventListener(type, (e) => {
        if (e.cancelable) e.preventDefault();
        if (!drag) return;
        endDrag();
        touching = e.touches.length;
        offer("text");
      }, { passive: false, signal });
    }
  }

  // ---- what else moves -----------------------------------------------------

  /** The menu comes back when everything has been still for a moment. */
  const later = (): void => {
    clearTimeout(scrolls);
    scrolls = setTimeout(() => {
      if (touching > 0 && !finger?.isHeld && !drag) return later();
      scrolls = undefined;
      placeTheMenu();
    }, 150);
  };
  const onScroll = (ev: Event): void => {
    if (!menuFor || !isWithin(ev.target, container)) return;
    later();
    placeTheMenu();
  };
  window.addEventListener("scroll", onScroll, { capture: true, passive: true, signal });
  for (const around of shadowsAround(container)) around.addEventListener("scroll", onScroll, { capture: true, passive: true, signal });
  const onResize = (): void => {
    if (hasHandles) placeHandles();
    if (menuFor) later();
  };
  window.addEventListener("resize", onResize, { signal });
  window.visualViewport?.addEventListener("resize", onResize, { signal });
  const sizes = new ResizeObserver(onResize);
  sizes.observe(container);

  window.addEventListener("pointerdown", (ev) => {
    if (menu.contains(ev.target as Node)) return;
    const isInside = ev.composedPath().includes(container);
    // The ribbon is ours as well. A list or a dialog belongs to whoever opened it.
    const path = ev.composedPath().filter((e) => e instanceof Element);
    const editor = path.find((e) => e.classList.contains("wordcanvas-root"));
    if (isInside || editor || !path.some((e) => /(^|\s)cw-/.test(e.getAttribute("class") ?? ""))) isLastHere = isInside || (!!editor && editor.contains(container));
    if (isInside && ev.pointerType === "mouse") { // a pencil is as good as a finger
      isFinger = hasHandles = false;
      menuFor = null;
      update();
    } else if (!isInside && menuFor) hideMenu(); // something of the ribbon, which may open over it
  }, { capture: true, signal });
  window.addEventListener("keydown", (ev) => {
    if (ev.key === "Escape") hideMenu();
    const at = document.activeElement;
    // Holding a word leaves the keys of a phone alone. Those of a real keyboard are for what is selected.
    if (hasHandles && isLastHere && (!at || at === document.body)) deps.focus();
    const isCtrl = ev.ctrlKey || ev.metaKey;
    if ((ev.shiftKey && /^(Arrow|Home|End|Page)/.test(ev.key)) || (isCtrl && ev.key.toLowerCase() === "a")) {
      isFinger = hasHandles = false; // selected by keyboard, that gets what a mouse gets
      hideMenu();
      update();
    }
  }, { capture: true, signal });

  return {
    update,
    isBusy: () => !!finger?.isHeld || !!drag,
    isByFinger: () => isFinger,
    isMenuShown: () => isShown,
    offer,
    hideMenu,
    destroy(): void {
      life.abort();
      endFinger();
      endDrag();
      clearTimeout(scrolls);
      sizes.disconnect();
      menu.remove();
      for (const el of Object.values(handles)) el.remove();
      OWN.forEach((name, i) => (before[i] ? container.style.setProperty(name, before[i]) : container.style.removeProperty(name)));
    },
  };
}
