// TOC context toolbar: appears at the caret inside a Table-of-Contents entry, with a
// "Update contents". Collapsed-caret only.

import { createFloatingBar, injectCtxBarCss, type ContextToolbar } from "./contextToolbar";
import type { AnchorRect } from "./floatingBarPosition";
import { say } from "../texts/en/bars";

export interface TocContextToolbarDeps {
  /** True when the caret is inside a TOC entry. */
  inToc(): boolean;
  /** True when it is an entry of a list of captions instead. */
  inCaptionList(): boolean;
  /** True when a non-empty range is selected (defers to the format bar then). */
  hasRangeSelection(): boolean;
  anchorRect(): AnchorRect | null;
  update(): void;
}

/** The TOC bar as a ContextToolbar (priority 22). */
export function createTocContextToolbar(deps: TocContextToolbarDeps): ContextToolbar {
  injectCtxBarCss();
  const fb = createFloatingBar({ className: "cw-ctxbar", ariaLabel: say("bars.tableOfContents") });

  const b = document.createElement("button");
  b.type = "button";
  b.textContent = say("bars.updateContents");
  b.addEventListener("click", () => deps.update());
  fb.el.appendChild(b);

  return {
    id: "toc",
    priority: 22,
    resolve: (): AnchorRect | null => {
      if (deps.hasRangeSelection() || !deps.inToc()) return null;
      b.textContent = deps.inCaptionList() ? say("bars.updateList") : say("bars.updateContents");
      return deps.anchorRect();
    },
    show: (anchor, viewport) => fb.place(anchor, viewport),
    hide: () => fb.hide(),
    destroy: () => fb.destroy(),
  };
}
