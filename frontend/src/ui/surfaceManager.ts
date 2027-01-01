// Arbiter for one editor's overlapping "surfaces" — floating dialogs (Font,
// Paragraph, Page Layout, Style Manager, …), the find/replace bar, the command
// palette and the fidelity panel. It owns z-order, dialog exclusivity, and a
// single Escape → close-the-topmost, so surfaces never occlude each other or
// fight over Escape.
//
// Every editor instance creates its OWN manager and disposes it on destroy():
// several WordCanvas instances may share a page, and a dialog or Escape in one
// must not touch another's (#260). Surfaces mount on <body>, outside the editor's
// root, so an instance recognises its own by asking its manager.
//
// Intentionally page-global, and why:
//   - `live` / `active` below: deciding WHICH instance a key press belongs to is
//     inherently a page-level question when focus is on <body>. They hold only
//     references to live managers; no surface state.
//   - injectCssOnce ids (ui/styles.ts): one shared <style> per page is the point.
//   - the notice host (app/notice.ts): toasts from all instances share one corner
//     stack so they don't overlap.
//   - nextFieldId (ui/inputDialog.ts), shells (ui/dialogShell.ts): element ids must be
//     unique per page.

import { isForComposing } from "../input/keymap";

export interface ManagedSurface {
  /** The positioned root whose z-index the manager controls (a dialog backdrop
   *  or the find bar). */
  el: HTMLElement;
  /** Close + tear the surface down. Must be idempotent — the manager may call it
   *  during exclusivity eviction, an Escape, or dispose(). */
  close: () => void;
  /** "dialog" surfaces are mutually exclusive: opening one evicts any other open
   *  dialog of the same editor. "overlay" surfaces (the find bar) coexist and
   *  simply stack on top. */
  kind: "dialog" | "overlay";
}

export interface SurfaceHandle {
  /** Remove this surface from the stack (call from the surface's own close()). */
  release(): void;
}

export interface SurfaceManager {
  /** Register a surface as open. Applies exclusivity + z-order and returns a
   *  handle the surface releases when it closes. */
  open(surface: ManagedSurface): SurfaceHandle;
  /** Whether a page-level key event belongs to this editor: it targets this
   *  editor (or one of its surfaces), or it targets neither editor and this one
   *  was used last. At most one live manager answers true: none does for a key
   *  pressed in a dialog of the page, or things would open behind it. */
  ownsEvent(e: Event): boolean;
  /** For what closes: the keyboard goes to the text if it was in `from`, on a button of the
   *  editor or nowhere, so that typing goes on where the cursor is. A field that somebody has
   *  gone to since keeps it. A surface that is released does this by itself. */
  focusText(from: HTMLElement): void;
  /** Close every surface and drop all listeners. */
  dispose(): void;
}

// Above context menus (1300); below the notice/organize-pages max-z overlays.
const BASE_Z = 1400;
const STEP = 10;

interface LiveManager {
  contains(target: EventTarget | null): boolean;
}
const live: LiveManager[] = [];
let active: LiveManager | null = null;

/** `focus` puts the keyboard into the text. */
export function createSurfaceManager(root: HTMLElement, focus: () => void, win: EventTarget = window): SurfaceManager {
  const stack: ManagedSurface[] = [];
  const ac = new AbortController();

  // A surface torn down without going through its close() (a host detaching the
  // node) never releases its handle, so ignore those or Escape is swallowed by a
  // detached entry.
  const pruneDetached = (): void => {
    while (stack.length > 0 && !stack[stack.length - 1]!.el.isConnected) stack.pop();
  };

  const self: LiveManager = {
    contains: (target) => {
      const node = target as Node | null;
      return root.contains(node) || stack.some((s) => s.el.contains(node));
    },
  };
  live.push(self);
  active ??= self;

  const ownsEvent = (e: Event): boolean => {
    if (e.type === "keydown" && isForComposing(e as KeyboardEvent)) return false; // Escape gives up the word, not the dialog
    const owner = live.find((m) => m.contains(e.target));
    if (owner) return owner === self;
    const dialog = (e.target as Element | null)?.closest?.("dialog, [role=dialog], [role=alertdialog]");
    return active === self && (!dialog || dialog.contains(root));
  };

  const markActive = (e: Event): void => {
    if (self.contains(e.target)) active = self;
  };
  win.addEventListener("pointerdown", markActive, { capture: true, signal: ac.signal });
  win.addEventListener("focusin", markActive, { capture: true, signal: ac.signal });

  // Capture-phase so it wins over the editor's own key handling. Only the
  // TOPMOST surface closes per press.
  win.addEventListener(
    "keydown",
    (ev) => {
      const e = ev as KeyboardEvent;
      if (e.key !== "Escape") return;
      pruneDetached();
      const top = stack[stack.length - 1];
      if (!top || !ownsEvent(e)) return;
      e.preventDefault();
      // Also keeps it from the other editors' listeners on this same window: once this
      // surface is gone, they could take the event for theirs.
      e.stopImmediatePropagation();
      top.close();
    },
    { capture: true, signal: ac.signal },
  );

  // Re-assign z-index by stack position so the most-recently-opened surface is on
  // top and Escape always targets what the user last summoned.
  const restack = (): void => {
    stack.forEach((s, i) => {
      s.el.style.zIndex = String(BASE_Z + i * STEP);
    });
  };

  const focusText = (from: HTMLElement): void => {
    if (ac.signal.aborted) return;
    const at = document.activeElement;
    if (!at || at === document.body || from.contains(at) || (root.contains(at) && !at.matches("input, textarea, select"))) focus();
  };

  return {
    open(surface) {
      if (surface.kind === "dialog") {
        // Iterate a copy: close() releases, mutating the stack.
        for (const other of [...stack]) if (other.kind === "dialog") other.close();
      }
      stack.push(surface);
      active = self;
      restack();
      // A dialog takes the keyboard, also one that doesn't say where to.
      if (surface.kind === "dialog") {
        setTimeout(() => {
          if (!stack.includes(surface) || surface.el.contains(document.activeElement)) return;
          const controls = [...surface.el.querySelectorAll<HTMLElement>("input, select, textarea, button, [tabindex='0']")].filter((c) => c.offsetParent && !c.matches(":disabled"));
          (controls.find((c) => c.textContent !== "×") ?? controls[0])?.focus();
        }, 0);
      }
      return {
        release(): void {
          const i = stack.indexOf(surface);
          if (i < 0) return;
          stack.splice(i, 1);
          restack();
          focusText(surface.el);
        },
      };
    },
    ownsEvent,
    focusText,
    dispose(): void {
      ac.abort();
      for (const s of [...stack]) s.close();
      stack.length = 0;
      const i = live.indexOf(self);
      if (i >= 0) live.splice(i, 1);
      if (active === self) active = live[live.length - 1] ?? null;
    },
  };
}
