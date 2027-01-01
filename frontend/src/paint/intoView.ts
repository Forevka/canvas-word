// Scrolling to something in the document: the editor's own scroll area first, then those of the
// page around it, as a browser does for its own text fields. One of the host's may be the only
// one that scrolls, when the editor is as tall as its document.

interface Box {
  left: number;
  top: number;
  right: number;
  bottom: number;
}

export type Room = Pick<Box, "top" | "bottom">;

/** Room left between what was scrolled to and the edge. */
const ROOM = 32;

/** The part of the window that can be seen. A phone's keyboard lies over the rest. */
export function seenOfWindow(): Box {
  const v = window.visualViewport;
  const { clientWidth, clientHeight } = document.documentElement;
  return v
    ? { left: v.offsetLeft, top: v.offsetTop, right: v.offsetLeft + v.width, bottom: v.offsetTop + v.height }
    : { left: 0, top: 0, right: clientWidth, bottom: clientHeight };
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
    const now = at();
    const area = isInWindow ? shared(areaOf(e), { ...seenOfWindow(), ...room?.() }) : areaOf(e);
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
