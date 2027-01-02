// Floating format mini-toolbar — Word's selection toolbar. Appears just above a
// text selection with quick character formatting so common edits don't require a
// trip to the ribbon.
//
// Its controls, order, and caret behavior are driven by the resolved
// `floatingToolbar` config (built-in ids + "|" separators + custom buttons), so an
// embedder can trim it to a couple of buttons or bolt on their own macros. Pure
// presentation + wiring: the host (editorApp.ts) injects how to read the live
// selection geometry / current format and how to apply each edit.

import type { CurrentFormat } from "../index";
import type {
  FloatingToolbarButtonSpec,
  FloatingToolbarItem,
  ResolvedFloatingToolbar,
} from "../config";
import { injectCssOnce } from "./styles";
import { showContextMenu, type MenuEntry } from "./contextMenu";
import type { AnchorRect } from "./floatingBarPosition";
import { createFloatingBar, type ContextToolbar } from "./contextToolbar";
import { say } from "../texts/en/bars";

/** The edits a built-in bar button performs — each keeps the current selection. */
export interface FloatingFormatBarActions {
  toggle(key: "bold" | "italic" | "underline" | "strikethrough"): void;
  setFontFamily(value: string): void;
  setFontSizePt(pt: number): void;
  setColor(color: string): void;
  setHighlight(color: string): void;
  clearHighlight(): void;
  clearFormatting(): void;
}

export interface FloatingFormatBarDeps {
  /** Viewport (client-px) anchor rect for the selection, or null when there's none. */
  anchorRect(): AnchorRect | null;
  /** Live character format at the selection — pressed state + current font/size. */
  format(): CurrentFormat;
  /** True when a non-empty (range) selection exists. Combined with `config.onCaret`
   *  to decide whether the bar shows. */
  hasRangeSelection(): boolean;
  /** Font family choices for the picker ({ value, label }). */
  fonts(): { value: string; label: string }[];
  /** px→pt for the size readout (Word shows points). */
  pxToPt(px: number): number;
  /** Return caret focus to the editor after a built-in action. */
  focus(): void;
  /** Resolved config: enabled flag, caret behavior, and the button list. */
  config: ResolvedFloatingToolbar;
  /** Built-in edits. */
  actions: FloatingFormatBarActions;
  /** Invoke a custom button (host wires it to the ribbon action context). */
  runCustomButton(button: FloatingToolbarButtonSpec): void;
}

/** A small, Word-like highlight palette for the highlight dropdown, plus "None". */
const HIGHLIGHT_COLORS = [
  { label: "bars.yellow", value: "#ffff00" },
  { label: "bars.brightGreen", value: "#00ff00" },
  { label: "bars.turquoise", value: "#00ffff" },
  { label: "bars.pink", value: "#ff00ff" },
  { label: "bars.gray", value: "#bfbfbf" },
] as const;

/** Word's standard colours, for text. */
const TEXT_COLORS = [
  { label: "bars.black", value: "#000000" },
  { label: "bars.gray", value: "#7f7f7f" },
  { label: "bars.darkRed", value: "#c00000" },
  { label: "bars.red", value: "#e00000" },
  { label: "bars.orange", value: "#ed7d31" },
  { label: "bars.green", value: "#00803c" },
  { label: "bars.blue", value: "#0070c0" },
  { label: "bars.darkBlue", value: "#002060" },
  { label: "bars.purple", value: "#7030a0" },
] as const;
const chip = (color: string): string => `<span style="display:inline-block;width:12px;height:12px;border:1px solid #999;background:${color}"></span>`;

const SIZE_PRESETS = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 48, 72];

const CSS = `
.cw-fmtbar{position:fixed;display:none;align-items:center;gap:1px;z-index:41;
  background:#fff;border:1px solid #c8c6c4;border-radius:6px;padding:3px;
  box-shadow:0 3px 12px rgba(0,0,0,.18);font:13px Arial,sans-serif;color:#323130;
  user-select:none;white-space:nowrap;}
.cw-fmtbar button{height:26px;min-width:26px;display:inline-flex;align-items:center;
  justify-content:center;gap:2px;padding:0 5px;border:1px solid transparent;border-radius:4px;
  background:transparent;cursor:pointer;color:#323130;font:13px Arial,sans-serif;}
.cw-fmtbar button:hover{background:#e1dfdd;}
.cw-fmtbar button.active{background:#cfe2ff;border-color:#9ac2ff;}
.cw-fmtbar .cw-fmtbar-font{min-width:74px;max-width:120px;justify-content:space-between;overflow:hidden;}
.cw-fmtbar .cw-fmtbar-font .lbl{overflow:hidden;text-overflow:ellipsis;}
.cw-fmtbar .cw-fmtbar-size{min-width:34px;}
.cw-fmtbar .cw-fmtbar-b{font-weight:700;}
.cw-fmtbar .cw-fmtbar-i{font-style:italic;font-family:Georgia,serif;}
.cw-fmtbar .cw-fmtbar-u{text-decoration:underline;}
.cw-fmtbar .cw-fmtbar-s{text-decoration:line-through;}
.cw-fmtbar .cw-fmtbar-hl{font-weight:700;border-bottom:3px solid #ffff00;border-radius:2px;}
.cw-fmtbar .cw-fmtbar-color{font-weight:700;border-bottom:3px solid #e00000;border-radius:2px;}
.cw-fmtbar .cw-fmtbar-caret{font-size:10px;color:#605e5c;}
.cw-fmtbar .sep{width:1px;height:18px;background:#e1dfdd;margin:0 3px;flex:0 0 auto;}
@media (prefers-color-scheme: dark){
  :root[data-theme="dark"] .cw-fmtbar{background:#2b2b2b;border-color:#4a4a4a;color:#e6e6e6;}
  :root[data-theme="dark"] .cw-fmtbar button{color:#e6e6e6;}
  :root[data-theme="dark"] .cw-fmtbar button:hover{background:#3c3c3c;}
  :root[data-theme="dark"] .cw-fmtbar button.active{background:#264b73;border-color:#3d6ba5;}
  :root[data-theme="dark"] .cw-fmtbar .sep{background:#4a4a4a;}
}`;

/** The text selection format bar as a ContextToolbar (priority 20 — below the image
 *  bar, so a selected image wins). */
export function createFloatingFormatBar(deps: FloatingFormatBarDeps): ContextToolbar {
  injectCssOnce("cw-fmtbar-styles", CSS);

  const fb = createFloatingBar({ className: "cw-fmtbar", ariaLabel: say("bars.textFormatting") });
  const bar = fb.el;

  // Hidden native colour picker for text colour (applied on `change` so a drag is
  // one undo step), mirroring the ribbon's shared picker.
  const colorInput = document.createElement("input");
  colorInput.type = "color";
  colorInput.style.cssText = "position:fixed;left:-9999px;width:0;height:0;";
  document.body.appendChild(colorInput);
  let lastColor = "#e00000";

  // Per-button state updaters, run on every refresh with the current format.
  const refreshers: ((f: CurrentFormat) => void)[] = [];

  const button = (cls: string, title: string, onClick: () => void): HTMLButtonElement => {
    const b = document.createElement("button");
    b.type = "button";
    if (cls) b.className = cls;
    b.title = title;
    b.addEventListener("click", onClick);
    bar.appendChild(b);
    return b;
  };
  const sep = (): void => {
    const s = document.createElement("div");
    s.className = "sep";
    bar.appendChild(s);
  };
  const caret = (): HTMLSpanElement => {
    const c = document.createElement("span");
    c.className = "cw-fmtbar-caret";
    c.textContent = "▾";
    return c;
  };
  const act = (fn: () => void): void => {
    fn();
    deps.focus();
  };
  // Reflect a toggle button's pressed state to both the visual class and assistive
  // tech (the bar is a role="toolbar", so its toggles should expose aria-pressed).
  const setPressed = (b: HTMLButtonElement, on: boolean): void => {
    b.classList.toggle("active", on);
    b.setAttribute("aria-pressed", String(on));
  };
  /** A pressable toggle button (seeds aria-pressed="false"). */
  const toggleButton = (cls: string, title: string, onClick: () => void): HTMLButtonElement => {
    const b = button(cls, title, onClick);
    b.setAttribute("aria-pressed", "false");
    return b;
  };
  const openMenu = (anchor: HTMLElement, entries: MenuEntry[]): void => {
    const r = anchor.getBoundingClientRect();
    showContextMenu(r.left, r.bottom + 2, entries);
  };

  // ---- built-in control builders -------------------------------------------
  const buildFont = (): void => {
    const b = button("cw-fmtbar-font", say("common.font"), () => {
      const cur = deps.format().fontFamily?.toLowerCase();
      openMenu(
        b,
        deps.fonts().map(
          (f): MenuEntry => ({
            kind: "item",
            label: f.label,
            ...(f.value.toLowerCase() === cur ? { shortcut: "✓" } : {}),
            onClick: () => act(() => deps.actions.setFontFamily(f.value)),
          }),
        ),
      );
    });
    const lbl = document.createElement("span");
    lbl.className = "lbl";
    lbl.textContent = say("common.font");
    b.append(lbl, caret());
    refreshers.push((f) => {
      if (f.fontFamily) {
        const match = deps.fonts().find((x) => x.value.toLowerCase() === f.fontFamily!.toLowerCase());
        lbl.textContent = match ? match.label : f.fontFamily;
      } else {
        lbl.textContent = say("common.font");
      }
    });
  };

  const buildFontSize = (): void => {
    const curPt = (): number => {
      const px = deps.format().fontSizePx;
      return px !== null ? deps.pxToPt(px) : 11;
    };
    button("", say("bars.shrinkFont"), () => act(() => deps.actions.setFontSizePt(curPt() - 1))).textContent = "A−";
    const sizeBtn = button("cw-fmtbar-size", say("bars.fontSize"), () =>
      openMenu(
        sizeBtn,
        SIZE_PRESETS.map(
          (p): MenuEntry => ({
            kind: "item",
            label: String(p),
            onClick: () => act(() => deps.actions.setFontSizePt(p)),
          }),
        ),
      ),
    );
    button("", say("bars.growFont"), () => act(() => deps.actions.setFontSizePt(curPt() + 1))).textContent = "A+";
    refreshers.push((f) => {
      sizeBtn.textContent = f.fontSizePx !== null ? String(deps.pxToPt(f.fontSizePx)) : "";
    });
  };

  const buildToggle = (
    cls: string,
    title: string,
    glyph: string,
    key: "bold" | "italic" | "underline" | "strikethrough",
    read: (f: CurrentFormat) => boolean,
  ): void => {
    const b = toggleButton(cls, title, () => act(() => deps.actions.toggle(key)));
    b.textContent = glyph;
    refreshers.push((f) => setPressed(b, read(f)));
  };

  const buildColor = (): void => {
    const pick = (color: string): void =>
      act(() => {
        lastColor = color;
        b.style.borderBottomColor = color;
        deps.actions.setColor(color);
      });
    const b = button("cw-fmtbar-color", say("bars.fontColour"), () =>
      openMenu(b, [
        ...TEXT_COLORS.map((c): MenuEntry => ({ kind: "item", label: say(c.label), icon: chip(c.value), onClick: () => pick(c.value) })),
        { kind: "sep" },
        {
          kind: "item",
          label: say("bars.moreColours"),
          onClick: () => {
            colorInput.value = lastColor;
            colorInput.onchange = () => pick(colorInput.value);
            colorInput.click();
          },
        },
      ]),
    );
    b.append(document.createTextNode("A"), caret());
  };

  const buildHighlight = (): void => {
    const b = toggleButton("cw-fmtbar-hl", say("bars.textHighlightColour"), () =>
      openMenu(b, [
        ...HIGHLIGHT_COLORS.map(
          (c): MenuEntry => ({
            kind: "item",
            label: say(c.label),
            icon: chip(c.value),
            onClick: () => act(() => deps.actions.setHighlight(c.value)),
          }),
        ),
        { kind: "sep" },
        { kind: "item", label: say("bars.noColour"), onClick: () => act(() => deps.actions.clearHighlight()) },
      ]),
    );
    b.append(document.createTextNode("H"), caret());
    refreshers.push((f) => setPressed(b, f.highlight));
  };

  const buildClear = (): void => {
    button("", say("bars.clearAllFormatting"), () => act(() => deps.actions.clearFormatting())).textContent = "⌫";
  };

  const buildCustom = (spec: FloatingToolbarButtonSpec): void => {
    const title = spec.tooltip ?? spec.label ?? spec.id;
    // Custom buttons drive the editor via the ribbon action context; the context
    // itself keeps the selection, so (unlike built-ins) they don't re-focus and can
    // safely open their own dialogs.
    const b = spec.active
      ? toggleButton("cw-fmtbar-custom", title, () => deps.runCustomButton(spec))
      : button("cw-fmtbar-custom", title, () => deps.runCustomButton(spec));
    if (spec.icon) b.innerHTML = spec.icon;
    else b.textContent = spec.label ?? spec.id;
    const { active } = spec;
    if (active) refreshers.push((f) => setPressed(b, active(f)));
  };

  const buildItem = (item: FloatingToolbarItem): void => {
    if (item === "|") return sep();
    if (typeof item !== "string") return buildCustom(item);
    switch (item) {
      case "font":
        return buildFont();
      case "fontSize":
        return buildFontSize();
      case "bold":
        return buildToggle("cw-fmtbar-b", say("bars.bold"), "B", "bold", (f) => f.bold);
      case "italic":
        return buildToggle("cw-fmtbar-i", say("bars.italic"), "I", "italic", (f) => f.italic);
      case "underline":
        return buildToggle("cw-fmtbar-u", say("bars.underline"), "U", "underline", (f) => f.underline);
      case "strikethrough":
        return buildToggle("cw-fmtbar-s", say("bars.strikethrough"), "S", "strikethrough", (f) => f.strikethrough);
      case "color":
        return buildColor();
      case "highlight":
        return buildHighlight();
      case "clearFormat":
        return buildClear();
      default:
        console.warn(`[wordcanvas] unknown floatingToolbar button: ${String(item)}`);
    }
  };

  for (const item of deps.config.buttons) buildItem(item);

  // ---- ContextToolbar contract ---------------------------------------------
  return {
    id: "text-format",
    priority: 20,
    // Active over a range (always) or at a bare caret when `onCaret` is set. The
    // manager owns mutual exclusion, so a selected image (higher priority) wins.
    resolve: (): AnchorRect | null => {
      if (!deps.config.enabled) return null;
      if (!(deps.config.onCaret || deps.hasRangeSelection())) return null;
      return deps.anchorRect();
    },
    show: (anchor, viewport) => {
      // Sync pressed state + labels BEFORE placing (label widths affect layout).
      const f = deps.format();
      for (const update of refreshers) update(f);
      fb.place(anchor, viewport);
    },
    hide: () => fb.hide(),
    destroy: () => {
      fb.destroy();
      colorInput.remove();
    },
  };
}
