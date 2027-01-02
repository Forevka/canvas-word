// Shape context toolbar (Word's drawing-shape hover bar): fill, outline, wrap, align,
// z-order and delete, shown above a selected drawing shape. Mirrors imageContextToolbar
// as a ContextToolbar so the shared manager coordinates it with the image/text/link
// bars. Priority 31 — just above the image bar (30), so a selected shape always wins.
// Fill and Outline open the host's shared colour popover (anchored to their button),
// the same picker font-colour / highlight use — no new colour UI.

import { ICONS } from "./icons";
import { createFloatingBar, injectCtxBarCss, type ContextToolbar } from "./contextToolbar";
import type { AnchorRect } from "./floatingBarPosition";
import { say } from "../texts/en/bars";

export interface ShapeContextToolbarActions {
  /** Open the fill picker anchored to `anchor` (the Fill button). */
  fill(anchor: HTMLElement): void;
  /** Open the outline picker (colour + width + dash) anchored to `anchor`. */
  outline(anchor: HTMLElement): void;
  /** Start (or re-enter) the shape's text box body — the "Add/Edit text" gesture. */
  addText(): void;
  wrapInline(): void;
  wrapSquare(): void;
  /** Move the shape to the behind-the-text layer. */
  layerBehind(): void;
  /** Move the shape to the in-front-of-the-text layer. */
  layerInFront(): void;
  alignLeft(): void;
  alignCenter(): void;
  alignRight(): void;
  bringToFront(): void;
  sendToBack(): void;
  /** F5 (issue #244): group the ≥2 selected shapes / ungroup the selected group. */
  group(): void;
  ungroup(): void;
  remove(): void;
}

export interface ShapeContextToolbarDeps {
  /** Viewport rect of the selected shape, or null when none is selected. */
  anchorRect(): AnchorRect | null;
  /** ≥2 shapes selected ⇒ show the Group button. */
  canGroup(): boolean;
  /** The selected shape is a group ⇒ show the Ungroup button. */
  canUngroup(): boolean;
  actions: ShapeContextToolbarActions;
}

/** The shape bar as a ContextToolbar (priority 31 — above the image bar). */
export function createShapeContextToolbar(deps: ShapeContextToolbarDeps): ContextToolbar {
  injectCtxBarCss();
  const fb = createFloatingBar({ className: "cw-ctxbar cw-iconbar", ariaLabel: say("bars.shape") });

  const ibtn = (icon: string, title: string, onClick: (btn: HTMLButtonElement) => void, cls = ""): HTMLButtonElement => {
    const b = document.createElement("button");
    if (cls) b.className = cls;
    b.innerHTML = icon;
    b.title = title;
    b.addEventListener("click", () => onClick(b));
    fb.el.appendChild(b);
    return b;
  };
  const sep = (): void => {
    const s = document.createElement("div");
    s.className = "sep";
    fb.el.appendChild(s);
  };

  ibtn(ICONS.shapeFill, say("bars.fillColour"), (b) => deps.actions.fill(b));
  ibtn(ICONS.outline, say("bars.outline"), (b) => deps.actions.outline(b));
  sep();
  ibtn(ICONS.shapeTextBox, say("bars.addOrEditText"), () => deps.actions.addText());
  sep();
  ibtn(ICONS.wrapInline, say("bars.inLineWithText"), () => deps.actions.wrapInline());
  ibtn(ICONS.wrapSquare, say("bars.wrapText"), () => deps.actions.wrapSquare());
  sep();
  // Layer vs text — the "behind / in front of text" concept, previously reachable
  // only from the right-click menu (issue #244 C2).
  ibtn(ICONS.behindText, say("bars.moveBehindText"), () => deps.actions.layerBehind());
  ibtn(ICONS.inFrontText, say("bars.moveInFrontOfText"), () => deps.actions.layerInFront());
  sep();
  ibtn(ICONS.alignLeft, say("bars.alignLeft"), () => deps.actions.alignLeft());
  ibtn(ICONS.alignCenter, say("bars.alignCenter"), () => deps.actions.alignCenter());
  ibtn(ICONS.alignRight, say("bars.alignRight"), () => deps.actions.alignRight());
  sep();
  ibtn(ICONS.bringFront, say("bars.bringToFront"), () => deps.actions.bringToFront());
  ibtn(ICONS.sendBack, say("bars.sendToBack"), () => deps.actions.sendToBack());
  // F5 (issue #244): Group/Ungroup — shown only when the selection warrants it
  // (their own separator hides with them so the bar stays tight).
  const groupSep = document.createElement("div");
  groupSep.className = "sep";
  fb.el.appendChild(groupSep);
  const groupBtn = ibtn(ICONS.group, say("bars.groupShapes"), () => deps.actions.group());
  const ungroupBtn = ibtn(ICONS.ungroup, say("bars.ungroup"), () => deps.actions.ungroup());
  sep();
  ibtn(ICONS.trash, say("bars.deleteShape"), () => deps.actions.remove(), "danger");

  return {
    id: "shape",
    priority: 31,
    resolve: (): AnchorRect | null => deps.anchorRect(),
    show: (anchor, viewport) => {
      const canGroup = deps.canGroup();
      const canUngroup = deps.canUngroup();
      groupBtn.style.display = canGroup ? "" : "none";
      ungroupBtn.style.display = canUngroup ? "" : "none";
      groupSep.style.display = canGroup || canUngroup ? "" : "none";
      fb.place(anchor, viewport);
    },
    hide: () => fb.hide(),
    destroy: () => fb.destroy(),
  };
}
