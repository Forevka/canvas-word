// Table context toolbar: appears above a MULTI-cell selection (2+ rows/columns) with
// the common table-editing actions — merge, insert/delete rows & columns — so they're
// reachable without switching to the Table ribbon tab. One of the built-in
// ContextToolbars coordinated by the shared manager.

import { ICONS } from "./icons";
import { createFloatingBar, injectCtxBarCss, type ContextToolbar } from "./contextToolbar";
import type { AnchorRect } from "./floatingBarPosition";
import { say } from "../texts/en/bars";

export interface TableContextToolbarActions {
  mergeCells(): void;
  insertRowAbove(): void;
  insertRowBelow(): void;
  insertColumnLeft(): void;
  insertColumnRight(): void;
  deleteRow(): void;
  deleteColumn(): void;
}

export interface TableContextToolbarDeps {
  /** Viewport bounding rect of the multi-cell selection, or null. */
  anchorRect(): AnchorRect | null;
  actions: TableContextToolbarActions;
}

/** The table bar as a ContextToolbar (priority 28 — below the image bar, above the
 *  hyperlink/text bars; a cell selection never coexists with those anyway). Shares the
 *  common `cw-ctxbar` base (`cw-iconbar` modifier) with the image/shape bars so the
 *  three floating object bars converge on one look (issue #244 C4). */
export function createTableContextToolbar(deps: TableContextToolbarDeps): ContextToolbar {
  injectCtxBarCss();
  const fb = createFloatingBar({ className: "cw-ctxbar cw-iconbar", ariaLabel: say("bars.table") });

  const btn = (icon: string, title: string, onClick: () => void, cls = ""): void => {
    const b = document.createElement("button");
    b.type = "button";
    if (cls) b.className = cls;
    b.innerHTML = icon;
    b.title = title;
    b.addEventListener("click", onClick);
    fb.el.appendChild(b);
  };
  const sep = (): void => {
    const s = document.createElement("div");
    s.className = "sep";
    fb.el.appendChild(s);
  };

  btn(ICONS.mergeCells, say("bars.mergeCells"), () => deps.actions.mergeCells());
  sep();
  btn(ICONS.rowAbove, say("bars.insertRowAbove"), () => deps.actions.insertRowAbove());
  btn(ICONS.rowBelow, say("bars.insertRowBelow"), () => deps.actions.insertRowBelow());
  btn(ICONS.colLeft, say("bars.insertColumnLeft"), () => deps.actions.insertColumnLeft());
  btn(ICONS.colRight, say("bars.insertColumnRight"), () => deps.actions.insertColumnRight());
  sep();
  btn(ICONS.deleteRow, say("bars.deleteRows"), () => deps.actions.deleteRow(), "danger");
  btn(ICONS.deleteCol, say("bars.deleteColumns"), () => deps.actions.deleteColumn(), "danger");

  return {
    id: "table",
    priority: 28,
    resolve: (): AnchorRect | null => deps.anchorRect(),
    show: (anchor, viewport) => fb.place(anchor, viewport),
    hide: () => fb.hide(),
    destroy: () => fb.destroy(),
  };
}
