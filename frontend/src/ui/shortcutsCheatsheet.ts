// Keyboard-shortcuts cheat sheet (Ctrl+/, critique A3). Built on the shared
// dialog shell (surface-managed, Escape/×-closable). The editing chords come
// from KEYMAP_ENTRIES — the same declarative list the keymap handler is defined
// beside — so the sheet can't silently drift from what the keys actually do; the
// app-chrome / clipboard groups are listed here, and any embedder command with a
// keybinding is appended live.

import { createDialogShell } from "./dialogShell";
import type { SurfaceManager } from "./surfaceManager";
import { KEYMAP_ENTRIES } from "../input/keymap";
import { say } from "../texts/en/keys";

export interface ShortcutGroup {
  title: string;
  items: { chord: string; label: string }[];
}

const CSS = `
.cw-keys-backdrop{position:fixed;inset:0;z-index:1100;background:rgba(20,22,26,.32);}
.cw-keys-modal{position:fixed;min-width:min(94vw,520px);max-width:min(94vw,720px);background:#fff;border:1px solid #d0d5dd;border-radius:12px;
  box-shadow:0 16px 50px rgba(0,0,0,.26);font:13px/1.45 system-ui,Segoe UI,Arial,sans-serif;color:#1a1a2e;display:flex;flex-direction:column;overflow:hidden;}
.cw-keys-head{display:flex;align-items:center;justify-content:space-between;padding:12px 16px 10px;cursor:move;}
.cw-keys-head h2{margin:0;font-size:15px;font-weight:600;color:#201f1e;}
.cw-keys-x{border:none;background:transparent;font-size:20px;line-height:1;cursor:pointer;color:#605e5c;}
.cw-keys-x:hover{color:#201f1e;}
.cw-keys-body{padding:4px 16px 16px;overflow:auto;max-height:70vh;}
.cw-keys-cols{columns:2;column-gap:28px;}
.cw-keys-group{break-inside:avoid;margin-bottom:14px;}
.cw-keys-group h3{margin:0 0 6px;font-size:11px;font-weight:700;letter-spacing:.04em;text-transform:uppercase;color:#8a8f98;}
.cw-keys-row{display:flex;align-items:center;justify-content:space-between;gap:12px;padding:3px 0;}
.cw-keys-row .lbl{color:#323130;min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;}
.cw-keys-row .keys{flex:0 0 auto;display:flex;gap:3px;}
.cw-keys-row kbd{font:inherit;font-size:11px;background:#f3f2f1;border:1px solid #d8d6d4;border-bottom-width:2px;border-radius:4px;padding:1px 6px;color:#3c4043;min-width:16px;text-align:center;}
@media (max-width:560px){.cw-keys-cols{columns:1;}}
.cw-keys-foot{padding:0;}
:root[data-theme="dark"] .cw-keys-modal{background:#26282c;color:#e6e6e6;border-color:#4a4a4a;}
:root[data-theme="dark"] .cw-keys-head h2{color:#f0f0f0;}
:root[data-theme="dark"] .cw-keys-row .lbl{color:#d0d0d0;}
:root[data-theme="dark"] .cw-keys-row kbd{background:#1e1f22;border-color:#4a4a4a;color:#d0d0d0;}
`;

const isMac = typeof navigator !== "undefined" && /Mac|iPhone|iPad/.test(navigator.platform || navigator.userAgent);

/** Render a chord like "Ctrl+Shift+Z" as platform-appropriate <kbd> keys. */
function keysFor(chord: string): HTMLElement {
  const wrap = document.createElement("span");
  wrap.className = "keys";
  for (const part of chord.split("+")) {
    const k = document.createElement("kbd");
    k.textContent = isMac
      ? part === "Ctrl" || part === "Mod" ? "⌘" : part === "Alt" ? "⌥" : part === "Shift" ? "⇧" : part
      : part === "Mod" ? "Ctrl" : part;
    wrap.appendChild(k);
  }
  return wrap;
}

type Entry = (typeof KEYMAP_ENTRIES)[number];
/** The shortcuts of a group, without what this editor doesn't offer. */
export const shortcutsIn = (group: Entry["group"], off: (entry: Entry) => boolean = () => false): ShortcutGroup["items"] =>
  KEYMAP_ENTRIES.filter((e) => e.group === group && !off(e)).map((e) => ({ chord: e.chord, label: e.label() }));

/** Show the cheat sheet. `extraGroups` (e.g. embedder commands with keybindings)
 *  are appended after the built-ins. `off` leaves out what this editor doesn't offer. */
export function showShortcutsCheatsheet(surfaces: SurfaceManager, extraGroups: ShortcutGroup[] = [], off: (entry: Entry) => boolean = () => false): void {
  const groups: ShortcutGroup[] = [
    ...(["formatting", "paragraph", "insert", "breaks", "history"] as const).map((group) => ({ title: say(`keys.${group}`), items: shortcutsIn(group, off) })),
    {
      title: say("keys.clipboard"),
      items: [
        { chord: "Ctrl+X", label: say("keys.cut") },
        { chord: "Ctrl+C", label: say("keys.copy") },
        { chord: "Ctrl+V", label: say("keys.paste") },
        { chord: "Ctrl+Shift+V", label: say("keys.pasteWithoutFormatting") },
      ],
    },
    {
      title: say("keys.lists"),
      items: [
        { chord: "Tab", label: say("keys.demoteListItem") },
        { chord: "Shift+Tab", label: say("keys.promoteListItem") },
      ],
    },
    {
      title: say("keys.tabKey"),
      items: [
        { chord: "Tab", label: say("keys.tabIndentOrNextCell") },
        { chord: "Shift+Tab", label: say("keys.lessIndentOrCellBefore") },
        { chord: say("keys.escapeThenTab"), label: say("keys.leaveTheDocument") },
      ],
    },
    {
      title: say("keys.gettingAround"),
      items: [
        { chord: "Alt+F10", label: say("keys.goToTheRibbon") },
        { chord: "Shift+F10", label: say("keys.menuForWhatIsAtTheCursor") },
        { chord: "F6", label: say("keys.nextPictureShapeOrEquation") },
        { chord: "/", label: say("keys.insertOnAnEmptyLine") },
        { chord: "Escape", label: say("keys.backToTheText") },
      ],
    },
    {
      title: say("keys.application"),
      items: [
        { chord: "Ctrl+S", label: say("keys.save") },
        { chord: "Ctrl+P", label: say("keys.print") },
        { chord: "Ctrl+F", label: say("keys.find") },
        { chord: isMac ? "Ctrl+Shift+H" : "Ctrl+H", label: say("keys.replace") },
        { chord: "F3", label: say("keys.findNext") },
        { chord: "Ctrl+Shift+P", label: say("keys.commandPalette") },
        { chord: "Ctrl+/", label: say("keys.keyboardShortcuts") },
        { chord: "Ctrl+F1", label: say("keys.collapseExpandRibbon") },
      ],
    },
    ...extraGroups,
  ].filter((g) => g.items.length > 0);

  const shell = createDialogShell({ surfaces, prefix: "cw-keys", cssId: "cw-keys-styles", css: CSS, title: say("keys.keyboardShortcuts") });
  const cols = document.createElement("div");
  cols.className = "cw-keys-cols";
  shell.body.append(cols);
  for (const g of groups) {
    const gEl = document.createElement("div");
    gEl.className = "cw-keys-group";
    const h = document.createElement("h3");
    h.textContent = g.title;
    gEl.appendChild(h);
    for (const it of g.items) {
      const row = document.createElement("div");
      row.className = "cw-keys-row";
      const lbl = document.createElement("span");
      lbl.className = "lbl";
      lbl.textContent = it.label;
      row.append(lbl, keysFor(it.chord));
      gEl.appendChild(row);
    }
    cols.appendChild(gEl);
  }
}
