// Contextual right-click menu — a self-contained popup renderer. The editor
// (index.ts) detects what sits under the cursor and hands this module a list of
// sections; the matrix of which sections appear lives there, not here.
//
// Supports items, separators, group headers, one level of submenu, disabled and
// destructive styling, optional leading icons. Dismisses on outside-press,
// Escape, blur, or after an item runs. Clamps inside the viewport.

import { markLanguage } from "../texts/texts";
import { placeForList } from "./touchLayout";
import type { Feature } from "../features";
import { seenOfWindow } from "../paint/intoView";
import { putAbove, zeroOf } from "./aboveHost";
import { injectCssOnce } from "./styles";

export interface MenuItem {
  kind: "item";
  label: string;
  icon?: string; // innerHTML for a 16px glyph (optional)
  shortcut?: string;
  disabled?: boolean;
  danger?: boolean;
  /** Not offered by a host that leaves this out (`Features.menu`). */
  feature?: Feature;
  onClick: () => void;
}

export interface MenuSubmenu {
  kind: "submenu";
  label: string;
  icon?: string;
  items: MenuEntry[];
}

export type MenuEntry =
  | MenuItem
  | MenuSubmenu
  | { kind: "sep" }
  | { kind: "header"; label: string };

export interface ContextMenuHandle {
  close(): void;
  isOpen(): boolean;
  /** Whether it is being used by keyboard. */
  hasFocus(): boolean;
}

const MENU_CSS = `
.cw-menu{position:fixed;z-index:1300;min-width:200px;max-width:320px;background:#fff;
  border:1px solid #c8ccd1;border-radius:8px;padding:5px;
  box-shadow:0 6px 22px rgba(0,0,0,.22);font:13px Arial,sans-serif;color:#2b2f33;
  user-select:none;}
.cw-menu-item{display:flex;align-items:center;gap:9px;padding:6px 10px;border-radius:5px;
  cursor:default;white-space:nowrap;}
.cw-menu-item:hover:not(.cw-disabled),.cw-menu-item:focus{background:#e8eef9;}
.cw-menu-item:focus{outline:2px solid #2b579a;outline-offset:-2px;}
.cw-menu-item.cw-disabled{color:#9aa0a6;cursor:default;}
.cw-menu-item.cw-danger:hover:not(.cw-disabled){background:#fce8e6;color:#c5221f;}
.cw-menu-ico{width:16px;height:16px;display:inline-flex;align-items:center;justify-content:center;
  flex:0 0 16px;color:#5f6368;}
.cw-menu-ico svg{width:16px;height:16px;}
.cw-menu-lbl{flex:1 1 auto;}
.cw-menu-acc{color:#9aa0a6;font-size:12px;margin-left:14px;}
.cw-menu-arrow{color:#9aa0a6;margin-left:10px;}
.cw-menu-sep{height:1px;background:#e6e8eb;margin:5px 8px;}
.cw-menu-header{padding:5px 10px 2px;font-size:11px;color:#80868b;text-transform:uppercase;letter-spacing:.04em;}
/* For fingers: what is in a submenu opens under its row. */
.cw-menu-touch{min-width:230px;max-width:calc(100vw - 12px);box-sizing:border-box;font-size:16px;overscroll-behavior:contain;-webkit-touch-callout:none;-webkit-user-select:none;}
.cw-menu-touch .cw-menu-item{min-height:44px;box-sizing:border-box;padding:4px 14px;}
.cw-menu-touch .cw-menu-acc{display:none;}
.cw-menu-touch .cw-menu-inside{position:static;min-width:0;max-width:none;border:0;border-radius:0;box-shadow:none;padding:0 0 0 20px;font-size:inherit;}
.cw-menu-touch [aria-expanded=true] .cw-menu-arrow{transform:rotate(90deg);}`;

/** A button that was pressed with a key has a click without a count. */
export const pressedByKey = (): boolean => {
  const ev = window.event;
  return ev instanceof MouseEvent && ev.type === "click" && ev.detail === 0;
};

/** Render `entries` as a popup at (clientX, clientY).
 *
 *  By mouse, the focus stays where it is. An arrow key takes it into the menu, as does `focus`,
 *  which is on by itself when a button was pressed with a key. It goes back on closing. */
export function showContextMenu(
  clientX: number,
  clientY: number,
  entries: MenuEntry[],
  { focus = pressedByKey(), onClose, isTouch = false, from, over }: { focus?: boolean; onClose?: (menu: HTMLElement, chosen: boolean) => void; isTouch?: boolean; from?: { top: number; bottom: number } | undefined; over?: Element | undefined } = {},
): ContextMenuHandle {
  injectCssOnce("cw-menu-styles", MENU_CSS);
  let submenuEl: HTMLElement | null = null;
  const before = document.activeElement instanceof HTMLElement ? document.activeElement : null;

  const root = buildPanel(entries, () => close(true), true);
  if (isTouch) root.classList.add("cw-menu-touch");
  if (over) putAbove(root, over, 1300);
  else document.body.appendChild(root);
  placeAt(root, clientX, clientY);
  if (from) {
    // Beside the button that opened it, which stays in view.
    const { top, maxHeight } = placeForList(root.scrollHeight + 2, from, seenOfWindow());
    Object.assign(root.style, { top: `${top - zeroOf(root).top}px`, maxHeight: `${maxHeight}px` });
  }

  function close(chosen = false): void {
    if (!root.isConnected) return;
    if (hasFocus()) before?.focus({ preventScroll: true });
    onClose?.(root, chosen);
    submenuEl?.remove();
    submenuEl = null;
    root.remove();
    window.removeEventListener("mousedown", onOutside, true);
    window.removeEventListener("keydown", onKey, true);
    window.removeEventListener("blur", onBlurClose);
    window.removeEventListener("resize", onBlurClose);
  }

  const onOutside = (ev: MouseEvent): void => {
    const t = ev.target as Node;
    if (root.contains(t) || submenuEl?.contains(t)) return;
    close();
  };
  let typed = "";
  let typedAt = 0;
  const onKey = (ev: KeyboardEvent): void => {
    if (ev.timeStamp - typedAt > 1000) typed = "";
    const row = hasFocus() ? (document.activeElement as HTMLElement) : null;
    const panel = row?.parentElement ?? root;
    const rows = [...panel.querySelectorAll<HTMLElement>("[role=menuitem]")];
    const go = (i: number): void => rows[(i + rows.length) % rows.length]?.focus();
    const at = row ? rows.indexOf(row) : -1;
    if (ev.key === "Escape" || (ev.key === "Tab" && row)) close();
    else if (ev.key === "ArrowDown") go(at + 1);
    else if (ev.key === "ArrowUp") go(at < 0 ? -1 : at - 1);
    else if (!row) return; // still typing in the document
    else if (ev.key === "Home") go(0);
    else if (ev.key === "End") go(-1);
    else if (ev.key === "ArrowLeft") {
      if (panel === submenuEl) {
        const parent = root.querySelector<HTMLElement>("[aria-expanded=true]");
        closeSubmenu();
        parent?.focus();
      }
    } else if (ev.key === "Enter" || (ev.key === " " && !typed) || (ev.key === "ArrowRight" && row.hasAttribute("aria-haspopup"))) {
      row.dispatchEvent(new CustomEvent("choose"));
    } else if (ev.key.length === 1 && !ev.ctrlKey && !ev.metaKey && !ev.altKey) {
      // The beginning of a name, or one letter again and again for the next row with it.
      const key = ev.key.toLowerCase();
      typed = typed === key ? key : typed + key;
      typedAt = ev.timeStamp;
      const from = typed === key ? at + 1 : at;
      const next = [...rows.slice(from), ...rows.slice(0, from)].find((r) => r.querySelector(".cw-menu-lbl")?.textContent?.toLowerCase().startsWith(typed));
      next?.focus();
    } else if (ev.key !== "ArrowRight") return;
    ev.preventDefault();
    ev.stopPropagation();
  };
  const onBlurClose = (): void => close();

  // Defer listener attach a tick so the opening right-click doesn't self-close.
  setTimeout(() => {
    if (!root.isConnected) return; // closed or replaced already
    window.addEventListener("mousedown", onOutside, true);
    window.addEventListener("keydown", onKey, true);
    window.addEventListener("blur", onBlurClose);
    window.addEventListener("resize", onBlurClose);
  }, 0);

  // Submenu plumbing: a submenu row opens its panel to the side on hover. The
  // submenu overlaps the parent's right edge (no gap), so the pointer reaches
  // it without crossing other rows.
  function attachSubmenu(row: HTMLElement, sub: MenuSubmenu): void {
    row.setAttribute("aria-haspopup", "menu");
    row.setAttribute("aria-expanded", "false");
    const open = (): HTMLElement => {
      closeSubmenu();
      const panel = (submenuEl = buildPanel(sub.items, () => close(true), false));
      panel.setAttribute("aria-label", sub.label);
      row.setAttribute("aria-expanded", "true");
      if (isTouch) {
        panel.classList.add("cw-menu-inside");
        row.after(panel);
        // As much of it as there is room for, below its row.
        root.scrollTop = Math.max(root.scrollTop, Math.min(row.offsetTop - 5, panel.offsetTop + panel.offsetHeight + 5 - root.clientHeight));
        return panel;
      }
      panel.style.zIndex = root.style.zIndex;
      (root.parentElement ?? document.body).appendChild(panel);
      const r = row.getBoundingClientRect();
      placeAt(panel, r.right - 4, r.top - 5, r);
      return panel;
    };
    if (isTouch) row.addEventListener("click", () => (row.getAttribute("aria-expanded") === "true" ? closeSubmenu() : void open()));
    else row.addEventListener("mouseenter", open);
    row.addEventListener("choose", () => open().querySelector<HTMLElement>("[role=menuitem]")?.focus());
  }

  function closeSubmenu(): void {
    submenuEl?.remove();
    submenuEl = null;
    root.querySelector("[aria-expanded=true]")?.setAttribute("aria-expanded", "false");
  }

  function hasFocus(): boolean {
    const at = document.activeElement;
    return !!at && (root.contains(at) || !!submenuEl?.contains(at));
  }

  /** `isRoot` rows close any open submenu on hover; submenu-panel rows must NOT
   *  (else hovering a sub-item would remove the very submenu it lives in). */
  function buildPanel(items: MenuEntry[], dismiss: () => void, isRoot: boolean): HTMLElement {
    const panel = document.createElement("div");
    panel.className = "cw-menu";
    panel.setAttribute("role", "menu");
    markLanguage(panel);
    panel.addEventListener("contextmenu", (e) => e.preventDefault());
    // Keep the editor's focus (its hidden IME proxy) while the menu is used:
    // items fire on mouseup, so suppressing the default mousedown stops the menu
    // from stealing focus. Otherwise focus falls to <body> and the next
    // keystroke — typically Ctrl+Z to undo the menu action — is dropped until
    // the user clicks back into the document.
    panel.addEventListener("mousedown", (e) => e.preventDefault());
    for (const entry of items) {
      if (entry.kind === "sep") {
        const s = document.createElement("div");
        s.className = "cw-menu-sep";
        s.setAttribute("role", "separator");
        panel.appendChild(s);
        continue;
      }
      if (entry.kind === "header") {
        const h = document.createElement("div");
        h.className = "cw-menu-header";
        h.textContent = entry.label;
        panel.appendChild(h);
        continue;
      }
      const row = document.createElement("div");
      row.className = "cw-menu-item";
      row.setAttribute("role", "menuitem");
      row.tabIndex = -1;
      const ico = document.createElement("span");
      ico.className = "cw-menu-ico";
      ico.setAttribute("aria-hidden", "true");
      if (entry.icon) ico.innerHTML = entry.icon;
      const lbl = document.createElement("span");
      lbl.className = "cw-menu-lbl";
      lbl.textContent = entry.label;
      row.append(ico, lbl);
      if (entry.kind === "submenu") {
        const arrow = document.createElement("span");
        arrow.className = "cw-menu-arrow";
        arrow.textContent = "›";
        arrow.setAttribute("aria-hidden", "true");
        row.appendChild(arrow);
        attachSubmenu(row, entry);
      } else {
        if (entry.shortcut) {
          const acc = document.createElement("span");
          acc.className = "cw-menu-acc";
          acc.textContent = entry.shortcut;
          row.appendChild(acc);
        }
        if (entry.disabled) {
          row.classList.add("cw-disabled");
          row.setAttribute("aria-disabled", "true");
        }
        if (entry.danger) row.classList.add("cw-danger");
        if (!entry.disabled) {
          const choose = (): void => {
            dismiss();
            entry.onClick();
          };
          row.addEventListener(isTouch ? "click" : "mouseup", choose);
          row.addEventListener("choose", choose);
        }
      }
      // A ROOT row that is NOT a submenu closes any open submenu on hover —
      // never on submenu-panel rows, or navigating into one would dismiss it.
      if (isRoot && !isTouch && entry.kind !== "submenu") {
        row.addEventListener("mouseenter", closeSubmenu);
      }
      panel.appendChild(row);
    }
    return panel;
  }

  if (focus) root.querySelector<HTMLElement>("[role=menuitem]")?.focus();
  return { close, isOpen: () => root.isConnected, hasFocus };
}

/** Position a panel at (x,y), flipping/clamping to stay on-screen. `avoid` is a
 *  rect (the parent row) a submenu should flip to the left of when needed. */
function placeAt(el: HTMLElement, x: number, y: number, avoid?: DOMRect): void {
  // Not under a phone's keyboard.
  const seen = matchMedia("(pointer: coarse)").matches ? seenOfWindow() : { left: 0, top: 0, right: window.innerWidth, bottom: window.innerHeight };
  const [vw, vh] = [seen.right, seen.bottom];
  // A menu taller than the viewport must scroll, not run off the bottom with
  // unreachable items (critique L5). Cap the height and let it scroll.
  el.style.maxHeight = `${vh - seen.top - 12}px`;
  el.style.overflowY = "auto";
  const r = el.getBoundingClientRect();
  let left = x;
  let top = y;
  if (left + r.width > vw - 6) {
    left = avoid ? avoid.left - r.width + 4 : vw - r.width - 6;
  }
  if (top + r.height > vh - 6) top = Math.max(seen.top + 6, vh - r.height - 6);
  const zero = zeroOf(el);
  el.style.left = `${Math.max(6, left) - zero.left}px`;
  el.style.top = `${Math.max(seen.top + 6, top) - zero.top}px`;
}
