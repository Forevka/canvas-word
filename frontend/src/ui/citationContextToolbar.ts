// Citation context toolbar: appears at the caret beside a citation, or under a selected list of
// sources, with what can be done with it.

import { createFloatingBar, injectCtxBarCss, type ContextToolbar } from "./contextToolbar";
import type { AnchorRect } from "./floatingBarPosition";

/** A citation at the caret, or a list of sources that is selected. */
export type CitedAtCaret =
  | { kind: "citation"; fieldId: string; tag: string | undefined }
  | { kind: "bibliography"; blockId: string; all: boolean };

export interface CitationContextToolbarDeps {
  target(): CitedAtCaret | null;
  hasRangeSelection(): boolean;
  anchorRect(target: CitedAtCaret): AnchorRect | null;
  actions: {
    edit(fieldId: string): void;
    remove(fieldId: string): void;
    openSource(tag?: string): void;
    listAll(blockId: string, all: boolean): void;
    removeList(blockId: string): void;
  };
}

/** The citation bar as a ContextToolbar (priority 25 — below the review bar, above notes). */
export function createCitationContextToolbar(deps: CitationContextToolbarDeps): ContextToolbar {
  injectCtxBarCss();
  const fb = createFloatingBar({ className: "cw-ctxbar", ariaLabel: "Citation" });
  const button = (label: string, title: string, onClick: () => void, cls = ""): void => {
    const b = document.createElement("button");
    b.type = "button";
    b.textContent = label;
    b.title = title;
    if (cls) b.className = cls;
    b.addEventListener("click", onClick);
    fb.el.appendChild(b);
  };

  let shown = "";
  return {
    id: "citation",
    priority: 25,
    resolve: (): AnchorRect | null => {
      const t = deps.target();
      return t && (t.kind === "bibliography" || !deps.hasRangeSelection()) ? deps.anchorRect(t) : null;
    },
    show: (anchor, viewport) => {
      const t = deps.target();
      if (!t) return;
      if (shown === JSON.stringify(t)) return fb.place(anchor, viewport);
      shown = JSON.stringify(t);
      fb.el.replaceChildren();
      fb.el.setAttribute("aria-label", t.kind === "citation" ? "Citation" : "List of sources");
      if (t.kind === "citation") {
        button("Edit", "Change the pages, add a source or leave out the author", () => deps.actions.edit(t.fieldId));
        if (t.tag) button("Open source", "See and correct what is known of this source", () => deps.actions.openSource(t.tag));
        button("Remove", "Remove this citation", () => deps.actions.remove(t.fieldId), "danger");
      } else {
        button(t.all ? "List only cited sources" : "List all sources", t.all ? "Leave out the sources that the text doesn't cite" : "Also list the sources that the text doesn't cite", () => deps.actions.listAll(t.blockId, !t.all));
        button("Sources", "Open the document's sources", () => deps.actions.openSource());
        button("Remove", "Remove this list", () => deps.actions.removeList(t.blockId), "danger");
      }
      fb.place(anchor, viewport);
    },
    hide: () => fb.hide(),
    destroy: () => fb.destroy(),
  };
}
