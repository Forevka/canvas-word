// Shared behavior for the editor's editing dialogs (Borders & Shading, content-
// control inspector, field constructor, TOC options): turn a centered, page-dimming
// backdrop+modal into a DRAGGABLE, NON-BLOCKING floating panel.
//
// Why: these dialogs edit the visible document, so dimming/trapping the page hides
// the very change being made. As a floating panel the document stays visible and
// interactive (edits are seen live), clicks outside don't dismiss it, and it can be
// dragged by its header out of the way.

import { seenOfWindow, zeroOfFixed } from "../paint/intoView";
import { injectCssOnce } from "./styles";

const DRAG_CSS = `
.cw-drag-handle{cursor:move;user-select:none;}
.cw-drag-handle::before{content:"⠿";color:#b0b4ba;font-size:14px;line-height:1;margin-right:4px;flex:0 0 auto;}`;

export interface FloatingDialogOptions {
  /** The full-screen backdrop element (made click-through). */
  backdrop: HTMLElement;
  /** The dialog box (positioned + draggable). */
  modal: HTMLElement;
  /** The element to drag the dialog by (usually its header). */
  handle: HTMLElement;
  /** Aborted on close — detaches the drag listeners. */
  signal: AbortSignal;
  /** Selector for descendants of `handle` that must NOT start a drag (e.g. the
   *  close "×" button). */
  noDrag?: string;
}

/** Make a backdrop+modal dialog a draggable, non-blocking floating panel. Call once
 *  after the dialog is in the DOM (it reads the modal's measured width to place it). */
export function makeFloatingDialog(o: FloatingDialogOptions): void {
  injectCssOnce("cw-drag-handle-styles", DRAG_CSS);
  const { backdrop, modal, handle, signal } = o;

  // Non-blocking layer: the page shows through and stays interactive; clicking
  // outside no longer closes the dialog (a floating tool, like Word's).
  backdrop.style.pointerEvents = "none";
  backdrop.style.background = "transparent";
  backdrop.style.display = "block";

  // Free-floating, positioned panel.
  modal.style.position = "fixed";
  modal.style.margin = "0";
  modal.style.pointerEvents = "auto";
  modal.classList.add("cw-floating");
  handle.classList.add("cw-drag-handle");

  const place = (left: number, top: number): void => {
    const maxLeft = Math.max(4, window.innerWidth - modal.offsetWidth - 6);
    const maxTop = Math.max(4, window.innerHeight - zeroOfFixed() - 44);
    modal.style.left = `${Math.min(Math.max(4, left), maxLeft)}px`;
    modal.style.top = `${Math.min(Math.max(4, top), maxTop)}px`;
  };
  // Default to the right so it doesn't cover the (often left-aligned) content.
  const toRight = (top: number): void => place(window.innerWidth - modal.offsetWidth - 24, top);
  toRight(72);
  // For fingers in what can be seen, as a keyboard may be open. Once it has its content, and so its height.
  // Elsewhere only when that content made it wider than the window has room for, or its close button can't be reached.
  queueMicrotask(() => {
    if (!window.matchMedia?.("(pointer: coarse)").matches) {
      if (modal.getBoundingClientRect().right > window.innerWidth) toRight(72);
      return;
    }
    const { top, bottom } = seenOfWindow();
    toRight(Math.max(top + 6, Math.min(top + 72, bottom - modal.offsetHeight - 6)) - zeroOfFixed());
  });

  let drag: { dx: number; dy: number } | null = null;
  handle.addEventListener(
    "mousedown",
    (ev) => {
      if (o.noDrag && (ev.target as HTMLElement).closest(o.noDrag)) return;
      const r = modal.getBoundingClientRect();
      drag = { dx: ev.clientX - r.left, dy: ev.clientY - r.top };
      ev.preventDefault();
    },
    { signal },
  );
  window.addEventListener("mousemove", (ev) => { if (drag) place(ev.clientX - drag.dx, ev.clientY - drag.dy - zeroOfFixed()); }, { signal });
  window.addEventListener("mouseup", () => { drag = null; }, { signal });
  if (!window.matchMedia?.("(pointer: coarse)").matches) return;
  // Fingers on a tablet. On a phone there is no room to move it to (touchSizes.ts).
  handle.style.touchAction = "none";
  handle.addEventListener("touchstart", (ev) => {
    const at = ev.touches[0];
    if (!at || ev.touches.length > 1 || (o.noDrag && (ev.target as HTMLElement).closest(o.noDrag))) return;
    const r = modal.getBoundingClientRect();
    drag = { dx: at.clientX - r.left, dy: at.clientY - r.top };
  }, { signal, passive: true });
  handle.addEventListener("touchmove", (ev) => {
    const at = ev.touches[0];
    if (drag && at) place(at.clientX - drag.dx, at.clientY - drag.dy - zeroOfFixed());
  }, { signal, passive: true });
  for (const end of ["touchend", "touchcancel"] as const) handle.addEventListener(end, () => { drag = null; }, { signal });
}
