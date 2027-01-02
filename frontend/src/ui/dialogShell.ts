// Shared scaffolding for the editor's floating dialogs (Font, Paragraph, Table
// Properties, Page Layout, Field Constructor, SDT Inspector, Style Manager, TOC
// Properties): the backdrop + modal + header(title, ×) + body + foot DOM, the
// Escape/×-to-close wiring, the teardown AbortController, and the floating-panel
// behavior (makeFloatingDialog) — previously copy-pasted per dialog.
//
// The shell deliberately does NOT own any CSS: each dialog keeps its own
// stylesheet (passed through to injectCssOnce untouched), because the scaffold
// rules intentionally differ per dialog (modal widths, backdrop shade). Class
// names stay `${prefix}-backdrop/-modal/-head/-x/-body/-foot`, so the rendered
// DOM is byte-identical to the hand-rolled version this replaces.

import { injectCssOnce } from "./styles";
import { makeFloatingDialog } from "./floatingDialog";
import type { SurfaceHandle, SurfaceManager } from "./surfaceManager";
import { say } from "../texts/en/common";
import { markLanguage } from "../texts/texts";

/** Dialogs opened on this page so far, for unique ids. */
let shells = 0;

export interface DialogShellOptions {
  /** The owning editor's surface manager (z-order, exclusivity, Escape). */
  surfaces: SurfaceManager;
  /** CSS class prefix, e.g. "cw-toc" → `cw-toc-backdrop`, `cw-toc-modal`, … */
  prefix: string;
  /** injectCssOnce id for the dialog's stylesheet. */
  cssId: string;
  /** The dialog's FULL stylesheet (scaffolding + content rules), unchanged. */
  css: string;
  /** Header title (an h2). Update later via the returned `titleEl`. */
  title: string;
  /** Extra header elements between the title and the × (unit selector, badge). */
  headExtras?: HTMLElement[];
  /** Additional no-drag selector(s) beyond the × button (comma-separated). */
  extraNoDrag?: string;
  /** Called exactly once when the dialog closes (×, Escape, or close()). */
  onClose?: () => void;
}

export interface DialogShell {
  backdrop: HTMLDivElement;
  modal: HTMLDivElement;
  head: HTMLDivElement;
  titleEl: HTMLHeadingElement;
  /** The header's × button (e.g. to set a tooltip). Already wired to close(). */
  closeBtn: HTMLButtonElement;
  /** Caller appends the dialog's content here. */
  body: HTMLDivElement;
  /** Caller appends the dialog's buttons here. */
  foot: HTMLDivElement;
  /** Aborted on close — attach any extra listeners with it. */
  signal: AbortSignal;
  /** Close + tear down (idempotent). Fires onClose once. */
  close(): void;
}

/** Build, mount, and wire one floating dialog. The caller populates `body` and
 *  `foot` afterwards — every modal's width is fixed by its CSS class (not by
 *  content), so the floating placement measured here stays correct. */
export function createDialogShell(o: DialogShellOptions): DialogShell {
  injectCssOnce(o.cssId, o.css);
  const div = (cls: string): HTMLDivElement => {
    const d = document.createElement("div");
    d.className = cls;
    return d;
  };
  const backdrop = div(`${o.prefix}-backdrop`);
  // Force en number formatting for descendant <input type="number"> so fractional
  // measurements (8.5", 10.5pt) render and parse with a DOT, not the OS-locale
  // comma that Chromium would otherwise use (critique V4 — a parsing hazard).
  backdrop.lang = "en";
  // In another language the dialog is marked as what it is, so that it is read out properly, and only these fields stay so.
  if (markLanguage(backdrop)) {
    const fields = (): void => backdrop.querySelectorAll<HTMLInputElement>('input[type="number"]:not([lang])').forEach((i) => (i.lang = "en"));
    new MutationObserver(fields).observe(backdrop, { childList: true, subtree: true });
  }
  const modal = div(`${o.prefix}-modal`);
  // role="dialog" + a title reference for assistive tech. Deliberately NO
  // aria-modal: these are non-blocking floating panels (the page under them
  // stays visible and interactive — see makeFloatingDialog), so claiming
  // modality would tell screen readers the rest of the page is inert.
  modal.setAttribute("role", "dialog");
  // Unique, because each editor on the page may have the same dialog open.
  const titleId = `${o.prefix}-title-${++shells}`;
  modal.setAttribute("aria-labelledby", titleId);
  // Prevent clicks inside the panel from reaching the page under the (click-
  // through) backdrop — every dialog did this.
  modal.addEventListener("mousedown", (e) => e.stopPropagation());

  const head = div(`${o.prefix}-head`);
  const titleEl = document.createElement("h2");
  titleEl.id = titleId;
  titleEl.textContent = o.title;
  const xBtn = document.createElement("button");
  xBtn.className = `${o.prefix}-x`;
  xBtn.setAttribute("aria-label", say("common.close"));
  xBtn.textContent = "×";
  head.append(titleEl, ...(o.headExtras ?? []), xBtn);

  const body = div(`${o.prefix}-body`);
  const foot = div(`${o.prefix}-foot`);
  modal.append(head, body, foot);
  backdrop.append(modal);
  document.body.append(backdrop);

  const ac = new AbortController();
  let closed = false;
  let surface: SurfaceHandle | null = null;
  const close = (): void => {
    if (closed) return;
    closed = true;
    surface?.release();
    backdrop.remove();
    ac.abort();
    o.onClose?.();
  };
  // Register with the surface manager: it assigns the z-index, evicts this
  // editor's other open dialog (exclusivity), and owns the single capture-phase Escape that
  // closes the topmost surface — so dialogs no longer stack and occlude, and the
  // find bar can never open behind a dialog again (critique L1).
  surface = o.surfaces.open({ el: backdrop, close, kind: "dialog" });
  makeFloatingDialog({
    backdrop,
    modal,
    handle: head,
    signal: ac.signal,
    noDrag: o.extraNoDrag ? `.${o.prefix}-x, ${o.extraNoDrag}` : `.${o.prefix}-x`,
  });
  xBtn.addEventListener("click", close);

  return { backdrop, modal, head, titleEl, closeBtn: xBtn, body, foot, signal: ac.signal, close };
}
