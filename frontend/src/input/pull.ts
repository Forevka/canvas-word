// A finger that pulls down at the top of a page makes a phone's browser load it again, and one
// that moves sideways past the end goes back to the page before. In an editor both happen by
// accident, and take away what isn't saved yet.
//
// Nothing here changes `html` or `body`: those are the host's. While anything of the host's can
// still scroll, the gesture goes there as before. In an iframe nobody can tell whether the page
// around it does, so there the gesture is left alone.
import { scrollersOf } from "../paint/intoView";

/** Is there room to scroll in it by hand, along `axis`? */
function scrolls(e: Element, axis: "X" | "Y"): boolean {
  if (axis === "X" ? e.scrollWidth <= e.clientWidth : e.scrollHeight <= e.clientHeight) return false;
  const how = (x: Element): string => getComputedStyle(x)[`overflow${axis}`];
  if (e !== document.scrollingElement) return /auto|scroll/.test(how(e));
  // The window takes what `html` says, or else what `body` says.
  const said = how(document.documentElement);
  return !/hidden|clip/.test(said === "visible" ? how(document.body) : said);
}

/** Could `target`, or anything around it, scroll up? */
function canGoUp(target: Element): boolean {
  if (scrolls(target, "Y") && target.scrollTop > 0) return true;
  return scrollersOf(target).some((e) => e.scrollTop > 0 && scrolls(e, "Y"));
}

/** Keeps such a gesture from reaching the browser when it starts in `root`. `pages` is where the document scrolls. */
export function keepPullsInside(root: HTMLElement, pages: HTMLElement, signal: AbortSignal): void {
  if (window.parent !== window) return;
  // Enough for Chrome and Firefox. It also ends the scrolling of the host, so only where that has none.
  const contain = (): void => {
    const around = scrollersOf(pages).slice(1);
    for (const axis of ["X", "Y"] as const) pages.style[`overscrollBehavior${axis}`] = around.some((e) => scrolls(e, axis)) ? "" : "contain";
  };
  contain();
  for (const type of ["pointerenter", "touchstart"]) pages.addEventListener(type, contain, { passive: true, signal });
  window.addEventListener("resize", contain, { signal });

  // Safari does it all the same (https://bugs.webkit.org/show_bug.cgi?id=275947), so the finger is stopped as well.
  let from: { x: number; y: number; id: number } | null = null;
  root.addEventListener("touchstart", ({ touches: [a, b] }) => void (from = a && !b ? { x: a.clientX, y: a.clientY, id: a.identifier } : null), { passive: true, signal });
  root.addEventListener(
    "touchmove",
    (ev) => {
      const t = ev.touches[0];
      if (!from || !t || t.identifier !== from.id || !ev.cancelable || ev.defaultPrevented) return;
      const [dx, dy] = [t.clientX - from.x, t.clientY - from.y];
      if (dy > Math.abs(dx) && !canGoUp(ev.target as Element)) ev.preventDefault();
    },
    { passive: false, signal },
  );
}
