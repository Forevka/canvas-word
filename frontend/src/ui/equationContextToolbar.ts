// Equation context toolbar: appears above a selected equation block — edit (opens the
// equation editor), align, delete. One of the built-in ContextToolbars.

import { ICONS } from "./icons";
import { createFloatingBar, injectCtxBarCss, type ContextToolbar } from "./contextToolbar";
import type { AnchorRect } from "./floatingBarPosition";
import { say } from "../texts/en/bars";

export interface EquationContextToolbarActions {
  edit(): void;
  alignLeft(): void;
  alignCenter(): void;
  alignRight(): void;
  /** Give it a number at the right margin. */
  number(): void;
  remove(): void;
}

export interface EquationContextToolbarDeps {
  /** Viewport rect of the selected equation, or null when none is selected. */
  anchorRect(): AnchorRect | null;
  /** Can the selected equation be given a number? */
  canNumber(): boolean;
  actions: EquationContextToolbarActions;
}

/** The equation bar as a ContextToolbar (priority 29 — just under the image bar). */
export function createEquationContextToolbar(deps: EquationContextToolbarDeps): ContextToolbar {
  injectCtxBarCss();
  const fb = createFloatingBar({ className: "cw-ctxbar", ariaLabel: say("bars.equation") });

  const btn = (icon: string, title: string, onClick: () => void, cls = ""): HTMLButtonElement => {
    const b = document.createElement("button");
    b.type = "button";
    if (cls) b.className = cls;
    b.innerHTML = icon;
    b.title = title;
    b.addEventListener("click", onClick);
    fb.el.appendChild(b);
    return b;
  };
  const sep = (): void => {
    const s = document.createElement("div");
    s.className = "sep";
    fb.el.appendChild(s);
  };

  btn(ICONS.stylePencil, say("bars.editEquation"), () => deps.actions.edit());
  sep();
  btn(ICONS.alignLeft, say("bars.alignLeft"), () => deps.actions.alignLeft());
  btn(ICONS.alignCenter, say("bars.alignCenter"), () => deps.actions.alignCenter());
  btn(ICONS.alignRight, say("bars.alignRight"), () => deps.actions.alignRight());
  const number = btn(`<span style="font-size:12px">(1)</span>`, say("bars.numberThisEquation"), () => deps.actions.number());
  sep();
  btn(ICONS.trash, say("bars.deleteEquation"), () => deps.actions.remove(), "danger");

  return {
    id: "equation",
    priority: 29,
    resolve: (): AnchorRect | null => deps.anchorRect(),
    show: (anchor, viewport) => {
      number.style.display = deps.canNumber() ? "" : "none";
      fb.place(anchor, viewport);
    },
    hide: () => fb.hide(),
    destroy: () => fb.destroy(),
  };
}
