// Scrolling to something in the document: the editor's own scroll area first, then those of the
// page around it, as a browser does for its own text fields. One of the host's may be the only
// one that scrolls, when the editor is as tall as its document.

import { createKeyboardHeight, type Told } from "./keyboardHeight";

interface Box {
  left: number;
  top: number;
  right: number;
  bottom: number;
}

export type Room = Pick<Box, "top" | "bottom">;

/** Room left between what was scrolled to and the edge. */
const ROOM = 32;

/** Chrome on an iPhone is the one that floats buttons of its own over the page (see keyboardHeight.ts). */
const hasOwnButtons = (): boolean => /\bCriOS\//.test(navigator.userAgent);
const keyboard = createKeyboardHeight();
/** What the browser says of the window, if it isn't zoomed in with two fingers. */
const told = (v: VisualViewport): Omit<Told, "time"> => ({ height: v.height, width: v.width, isOpen: v.scale < 1.01 && document.documentElement.clientHeight - v.height > 100 });

/** The part of the window that can be seen, as `getBoundingClientRect` counts. A phone's keyboard lies over the rest.
 *  Not from `offsetTop`: when an iPhone moves the page up for a field, the page counts as scrolled, and what is
 *  fixed is higher by its rects already. What can be seen then begins at 0 and not at `offsetTop`. */
export function seenOfWindow(): Box {
  const v = window.visualViewport;
  const { clientWidth, clientHeight } = document.documentElement;
  if (!v) return { left: 0, top: 0, right: clientWidth, bottom: clientHeight };
  const [left, top] = [v.pageLeft - scrollX, v.pageTop - scrollY];
  return { left, top, right: left + v.width, bottom: top + (hasOwnButtons() ? keyboard.of(told(v)) : v.height) };
}

/** Where `top: 0` of something with position: fixed is by its rect. 0, unless an iPhone has moved the page (see above):
 *  take it away from what is set as `top` there. */
export function zeroOfFixed(): number {
  const v = window.visualViewport;
  return v ? v.pageTop - scrollY - v.offsetTop : 0;
}
/** The lower edge of what is fixed, by its rect. */
export const endOfFixed = (): number => document.documentElement.clientHeight + zeroOfFixed();

let watching = 0;
let unwatch: AbortController | undefined;
/** Follows the keyboard for `seenOfWindow` as long as an editor is there. Before anything else that listens to the window. */
export function watchKeyboard(): () => void {
  const v = window.visualViewport;
  if (!v || !hasOwnButtons()) return () => {};
  if (watching++ === 0) {
    const { signal } = (unwatch = new AbortController());
    const isHidden = (): boolean => document.visibilityState === "hidden";
    /** Since when somebody is on the way to another app, or only in another window. */
    let blurredAt: number | null = null;
    const resized = (): void => {
      if (!isHidden() && blurredAt === null) keyboard.resized({ ...told(v), time: performance.now() });
    };
    resized();
    v.addEventListener("resize", resized, { signal });
    window.addEventListener("blur", (e) => void (e.target === window && (blurredAt ??= performance.now())), { signal });
    window.addEventListener("focus", (e) => {
      if (e.target !== window) return;
      blurredAt = null;
      resized();
    }, { signal });
    document.addEventListener("visibilitychange", () => {
      if (isHidden()) return keyboard.left(blurredAt ?? performance.now());
      blurredAt = null;
      keyboard.returned(performance.now());
    }, { capture: true, signal });
    let field: EventTarget | undefined;
    window.addEventListener("focusin", (e) => {
      const to = e.composedPath()[0];
      if (field && to !== field) keyboard.forget();
      field = to;
    }, { capture: true, signal });
  }
  let isDone = false;
  return () => {
    if (isDone) return;
    isDone = true;
    if (--watching === 0) unwatch?.abort();
  };
}

const boxOf = (e: Element): Box => {
  const { left, top } = e.getBoundingClientRect();
  return { left: left + e.clientLeft, top: top + e.clientTop, right: left + e.clientLeft + e.clientWidth, bottom: top + e.clientTop + e.clientHeight };
};
const shared = (a: Box, b: Box): Box => ({ left: Math.max(a.left, b.left), top: Math.max(a.top, b.top), right: Math.min(a.right, b.right), bottom: Math.min(a.bottom, b.bottom) });

/** What scrolls, from the inside out. The last one is the page's own, unless the editor is in
 *  something that stays where it is. */
export function scrollersOf(container: Element): Element[] {
  const out = [container];
  const root = document.scrollingElement;
  // The window takes over what `body` says about scrolling, unless `html` says something itself.
  const isPage = (e: Element): boolean => e === document.body && getComputedStyle(document.documentElement).overflowY === "visible";
  let isFixed = getComputedStyle(container).position === "fixed";
  for (let e: Element | null = container; !isFixed && (e = e.assignedSlot ?? e.parentElement ?? (e.getRootNode() as Partial<ShadowRoot>).host ?? null) && e !== root; ) {
    const { overflowX, overflowY, position } = getComputedStyle(e);
    if (!isPage(e) && [overflowX, overflowY].some((o) => o === "auto" || o === "scroll")) out.push(e);
    isFixed = position === "fixed";
  }
  return root && !isFixed ? [...out, root] : out;
}
const areaOf = (e: Element): Box => (e === document.scrollingElement ? seenOfWindow() : boxOf(e));
// Not `scrollTop +=`, which a page with smooth scrolling would do only by and by.
const scroll = (e: Element, left: number, top: number): void => e.scrollBy({ left, top, behavior: "instant" });

/** How far to scroll so that `from`..`to` is in `min`..`max`: not at all if it is. */
function missing(from: number, to: number, min: number, max: number): number {
  if (from >= min && to <= max) return 0;
  const room = Math.max(0, Math.min(ROOM, (max - min - (to - from)) / 2));
  return from < min || to - from > max - min ? from - min - room : to - max + room;
}

/** Scrolls until `at()`, which is in `container`, can be seen, and no further. In the middle of
 *  the area if `align` says so. `room`: what bars of ours leave of the window, asked
 *  after each scrolling, as they go along with it. */
export function bringIntoView(container: Element, at: () => Box, align: "nearest" | "center" = "nearest", room?: () => Room | null): void {
  if (align === "center") {
    const [now, area] = [at(), boxOf(container)];
    scroll(container, 0, (now.top + now.bottom - area.top - area.bottom) / 2);
  }
  const all = scrollersOf(container);
  // Then again within what can be seen at all: where the page doesn't scroll, the inner ones
  // have to bring it out from under a keyboard.
  for (const isInWindow of [false, true]) for (const e of all) {
    // First what bars of ours leave: they go along with what was scrolled, and may move the text.
    const left = isInWindow ? { ...seenOfWindow(), ...room?.() } : null;
    const area = left ? shared(areaOf(e), left) : areaOf(e);
    const now = at();
    const [x, y] = [missing(now.left, now.right, area.left, area.right), missing(now.top, now.bottom, area.top, area.bottom)];
    if (x !== 0 || y !== 0) scroll(e, x, y);
  }
}

/** The web components that `e` is in. What happens by scrolling in one isn't told outside of it. */
export function shadowsAround(e: Node): ShadowRoot[] {
  const out: ShadowRoot[] = [];
  for (let r = e.getRootNode(); r instanceof ShadowRoot; r = r.host.getRootNode()) out.push(r);
  return out;
}
/** Whether `e` is in `outer`, also through web components. */
export const isWithin = (outer: EventTarget | null, e: Node): boolean => outer === window || (outer instanceof Node && (outer.contains(e) || shadowsAround(e).some((r) => outer.contains(r.host))));

/** What can be seen of `container`. */
export const seenOf = (container: Element): Box => scrollersOf(container).map(areaOf).reduce(shared, seenOfWindow());

/** Scrolls by `y`, with the outer ones for what the inner ones can't. False if nothing moved. */
export function scrollAlong(container: Element, y: number): boolean {
  const all = y;
  for (const e of scrollersOf(container)) {
    if (Math.abs(y) < 1) break;
    const before = e.scrollTop;
    scroll(e, 0, y);
    y -= e.scrollTop - before;
  }
  return Math.abs(all - y) >= 1;
}
