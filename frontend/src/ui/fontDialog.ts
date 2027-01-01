// Font dialog — Word-style character formatting that goes beyond the ribbon's
// B/I/U: caps / small-caps / double strikethrough, underline STYLE + COLOR, the
// raise/lower baseline shift (w:position), horizontal width scaling (w:w),
// character spacing (letter spacing), the kerning threshold (w:kern), the
// emphasis mark (w:em), the outline / shadow / emboss / imprint text effects,
// and the fit-text target width (w:fitText). It presents the current selection's
// effective run style and, on Apply, hands a `Partial<CharStyle>` patch back to
// the caller — which routes it through `editor.setCharStyle` so the whole change
// is one undoable edit over the selection. Floating, non-blocking panel like the
// other editing dialogs (Borders & Shading, TOC options, field constructor).

import type { CharStyle, EmphasisMark, UnderlineStyle } from "@cw/shared";
import { createDialogShell } from "./dialogShell";
import type { SurfaceManager } from "./surfaceManager";
import { say } from "../texts/en/fontDialog";

/** The selection's effective run style, read from `editor.currentFormat()`. */
export interface FontDialogInitial {
  underline: boolean;
  underlineStyle: UnderlineStyle | null;
  underlineColor: string | null;
  caps: boolean;
  smallCaps: boolean;
  doubleStrikethrough: boolean;
  positionPx: number | null;
  widthScalePct: number | null;
  letterSpacingPx: number | null;
  kerningMinPx: number | null;
  emphasisMark: EmphasisMark | null;
  outline: boolean;
  shadow: boolean;
  emboss: boolean;
  imprint: boolean;
  fitTextPx: number | null;
}

export interface FontDialogOptions {
  /** The owning editor's surface manager. */
  surfaces: SurfaceManager;
  initial: FontDialogInitial;
  /** Apply the edited patch over the selection (one undoable edit). */
  onApply: (patch: Partial<CharStyle>) => void;
}

export interface FontDialogHandle {
  close(): void;
}

const UNDERLINE_STYLES: { value: UnderlineStyle | "none"; label: string }[] = [
  { value: "none", get label() { return say("fontDialog.none"); } },
  { value: "single", get label() { return say("fontDialog.single"); } },
  { value: "double", get label() { return say("fontDialog.double"); } },
  { value: "thick", get label() { return say("fontDialog.thick"); } },
  { value: "dotted", get label() { return say("fontDialog.dotted"); } },
  { value: "dash", get label() { return say("fontDialog.dashed"); } },
  { value: "dotDash", get label() { return say("fontDialog.dotDash"); } },
  { value: "dotDotDash", get label() { return say("fontDialog.dotDotDash"); } },
  { value: "wave", get label() { return say("fontDialog.wave"); } },
];

const EMPHASIS_MARKS: { value: EmphasisMark | "none"; label: string }[] = [
  { value: "none", get label() { return say("fontDialog.none"); } },
  { value: "dot", get label() { return say("fontDialog.dot"); } },
  { value: "comma", get label() { return say("fontDialog.comma"); } },
  { value: "circle", get label() { return say("fontDialog.circle"); } },
  { value: "underDot", get label() { return say("fontDialog.dotBelow"); } },
];

const CSS = `
.cw-font-backdrop{position:fixed;inset:0;z-index:1100;background:rgba(20,22,26,.38);display:flex;align-items:center;justify-content:center;}
.cw-font-modal{width:min(560px,94vw);max-height:88vh;display:flex;flex-direction:column;background:#fff;border-radius:10px;
  box-shadow:0 18px 56px rgba(0,0,0,.34);font:13px/1.5 Arial,sans-serif;color:#202124;overflow:hidden;}
.cw-font-head{display:flex;align-items:center;gap:10px;padding:13px 16px;border-bottom:1px solid #e6e8eb;}
.cw-font-head h2{margin:0;font-size:15px;font-weight:600;flex:1 1 auto;}
.cw-font-x{border:none;background:transparent;font-size:20px;line-height:1;color:#5f6368;cursor:pointer;width:28px;height:28px;border-radius:6px;}
.cw-font-x:hover{background:#e8eaed;}
.cw-font-body{padding:14px 16px;overflow:auto;display:flex;flex-direction:column;gap:14px;}
.cw-font-section{display:flex;flex-direction:column;gap:8px;}
.cw-font-section>label.head{font-size:11px;text-transform:uppercase;letter-spacing:.05em;color:#80868b;}
.cw-font-check{display:flex;align-items:center;gap:8px;font-size:13px;color:#3c4043;}
.cw-font-check input{width:16px;height:16px;}
.cw-font-checks{display:grid;grid-template-columns:1fr 1fr;gap:6px 18px;}
.cw-font-row{display:flex;align-items:center;gap:8px;}
.cw-font-row.dim{opacity:.45;}
.cw-font-row>span.lbl{flex:0 0 150px;color:#3c4043;}
.cw-font-body input[type=number],.cw-font-body select{height:30px;border:1px solid #d0d4d9;border-radius:6px;padding:0 8px;font:13px Arial,sans-serif;background:#fff;}
.cw-font-body input[type=number]{width:88px;}
.cw-font-body input[type=color]{width:42px;height:30px;border:1px solid #d0d4d9;border-radius:6px;padding:0 2px;background:#fff;cursor:pointer;}
.cw-font-foot{display:flex;align-items:center;gap:8px;padding:11px 16px;border-top:1px solid #e6e8eb;}
.cw-font-foot .spacer{flex:1 1 auto;}
.cw-font-btn{height:30px;padding:0 14px;border:1px solid #d0d4d9;border-radius:6px;background:#fff;cursor:pointer;font-size:13px;color:#3c4043;}
.cw-font-btn:hover{background:#f1f3f4;}
.cw-font-btn.primary{border-color:#1a73e8;background:#1a73e8;color:#fff;}
.cw-font-btn.primary:hover{background:#1864cc;}`;

const el = <K extends keyof HTMLElementTagNameMap>(tag: K, cls?: string, text?: string): HTMLElementTagNameMap[K] => {
  const e = document.createElement(tag);
  if (cls) e.className = cls;
  if (text !== undefined) e.textContent = text;
  return e;
};

const checkbox = (label: string, checked: boolean): { row: HTMLElement; input: HTMLInputElement } => {
  const row = el("label", "cw-font-check");
  const input = el("input");
  input.type = "checkbox";
  input.checked = checked;
  row.append(input, document.createTextNode(label));
  return { row, input };
};

const numberInput = (value: number | null, step: string, min?: string, max?: string): HTMLInputElement => {
  const i = el("input");
  i.type = "number";
  i.step = step;
  if (min !== undefined) i.min = min;
  if (max !== undefined) i.max = max;
  i.value = value === null ? "" : String(value);
  return i;
};

/** Parse a number input: blank or out-of-range ⇒ `undefined` (clears the field).
 *  `min`/`max` on the inputs are only UI hints, so the model patch re-validates
 *  here — a junk or impossible value (e.g. `widthScalePct=0`, negative kerning)
 *  must never reach the document. */
const numOrUndef = (raw: string, min?: number, max?: number): number | undefined => {
  const t = raw.trim();
  if (t === "") return undefined;
  const n = Number(t);
  if (!Number.isFinite(n)) return undefined;
  if (min !== undefined && n < min) return undefined;
  if (max !== undefined && n > max) return undefined;
  return n;
};

export function showFontDialog(opts: FontDialogOptions): FontDialogHandle {
  const init = opts.initial;

  const shell = createDialogShell({ surfaces: opts.surfaces, prefix: "cw-font", cssId: "cw-font-styles", css: CSS, title: say("common.font") });
  const { body, foot } = shell;

  // ---- Effects (caps / small-caps / double-strike / outline / shadow / …) ----
  const effects = el("div", "cw-font-section");
  const capsChk = checkbox(say("fontDialog.allCaps"), init.caps);
  const smallChk = checkbox(say("fontDialog.smallCaps"), init.smallCaps);
  const dstrikeChk = checkbox(say("fontDialog.doubleStrikethrough"), init.doubleStrikethrough);
  const outlineChk = checkbox(say("fontDialog.outline"), init.outline);
  const shadowChk = checkbox(say("fontDialog.shadow"), init.shadow);
  const embossChk = checkbox(say("fontDialog.emboss"), init.emboss);
  const imprintChk = checkbox(say("fontDialog.engrave"), init.imprint);
  const checks = el("div", "cw-font-checks");
  checks.append(capsChk.row, smallChk.row, dstrikeChk.row, outlineChk.row, shadowChk.row, embossChk.row, imprintChk.row);
  effects.append(el("label", "head", say("fontDialog.effects")), checks);
  body.append(effects);

  // ---- Underline (style + color) ----
  const underline = el("div", "cw-font-section");
  const uStyleSel = el("select");
  for (const s of UNDERLINE_STYLES) {
    const o = el("option");
    o.value = s.value;
    o.textContent = s.label;
    uStyleSel.append(o);
  }
  uStyleSel.value = init.underline ? (init.underlineStyle ?? "single") : "none";
  uStyleSel.setAttribute("aria-label", say("fontDialog.underlineStyle"));
  const uStyleRow = el("div", "cw-font-row");
  uStyleRow.append(el("span", "lbl", say("fontDialog.underlineStyle")), uStyleSel);
  const uColorRow = el("div", "cw-font-row");
  const uColorIn = el("input");
  uColorIn.type = "color";
  uColorIn.setAttribute("aria-label", say("fontDialog.underlineColor"));
  uColorIn.value = init.underlineColor ?? "#000000";
  const uAuto = checkbox(say("fontDialog.automatic"), init.underlineColor === null);
  uColorRow.append(el("span", "lbl", say("fontDialog.underlineColor")), uColorIn, uAuto.row);
  underline.append(el("label", "head", say("fontDialog.underline")), uStyleRow, uColorRow);
  body.append(underline);

  // ---- Spacing / position / scaling / kerning ----
  const spacing = el("div", "cw-font-section");
  const posIn = numberInput(init.positionPx, "1");
  const scaleIn = numberInput(init.widthScalePct, "1", "1", "600");
  const spacingIn = numberInput(init.letterSpacingPx, "0.5");
  const kernIn = numberInput(init.kerningMinPx, "0.5", "0");
  const fitIn = numberInput(init.fitTextPx, "1", "0");
  const row = (label: string, input: HTMLElement, suffix?: string): HTMLElement => {
    const r = el("div", "cw-font-row");
    r.append(el("span", "lbl", label), input);
    input.setAttribute("aria-label", suffix ? `${label}, ${suffix}` : label);
    if (suffix) r.append(el("span", undefined, suffix));
    return r;
  };
  spacing.append(
    el("label", "head", say("fontDialog.spacingPosition")),
    row(say("fontDialog.position"), posIn, "px"),
    row(say("fontDialog.scale"), scaleIn, "%"),
    row(say("fontDialog.characterSpacing"), spacingIn, "px"),
    row(say("fontDialog.kerningAtAbove"), kernIn, "px"),
    row(say("fontDialog.fitTextWidth"), fitIn, "px"),
  );
  body.append(spacing);

  // ---- Emphasis mark ----
  const emphasis = el("div", "cw-font-section");
  const emSel = el("select");
  for (const m of EMPHASIS_MARKS) {
    const o = el("option");
    o.value = m.value;
    o.textContent = m.label;
    emSel.append(o);
  }
  emSel.value = init.emphasisMark ?? "none";
  emphasis.append(el("label", "head", say("fontDialog.emphasisMark")), row(say("fontDialog.mark"), emSel));
  body.append(emphasis);

  const cancel = el("button", "cw-font-btn", say("common.cancel"));
  const apply = el("button", "cw-font-btn primary", say("common.apply"));
  foot.append(el("div", "spacer"), cancel, apply);

  const refresh = (): void => {
    const noUnderline = uStyleSel.value === "none";
    uColorRow.classList.toggle("dim", noUnderline);
    uColorIn.disabled = noUnderline || uAuto.input.checked;
    uAuto.input.disabled = noUnderline;
  };
  uStyleSel.addEventListener("change", refresh);
  uAuto.input.addEventListener("change", refresh);

  const read = (): Partial<CharStyle> => {
    const patch: Partial<CharStyle> = {
      // Emit explicit `false` for unchecked effects (not `undefined`) so the
      // dialog turns a flag OFF as reliably as ON — the patch asserts the full
      // effect state over the selection, Word-style.
      caps: capsChk.input.checked,
      smallCaps: smallChk.input.checked,
      doubleStrikethrough: dstrikeChk.input.checked,
      outline: outlineChk.input.checked,
      shadow: shadowChk.input.checked,
      emboss: embossChk.input.checked,
      imprint: imprintChk.input.checked,
      emphasisMark: emSel.value === "none" ? undefined : (emSel.value as EmphasisMark),
      positionPx: numOrUndef(posIn.value),
      widthScalePct: numOrUndef(scaleIn.value, 1, 600),
      // letterSpacingPx is `number` (no `| undefined`) — normal is 0, so a blank
      // field clears the spacing to 0 rather than removing the property.
      letterSpacingPx: numOrUndef(spacingIn.value) ?? 0,
      kerningMinPx: numOrUndef(kernIn.value, 0),
      fitTextPx: numOrUndef(fitIn.value, 0),
    };
    if (uStyleSel.value === "none") {
      patch.underline = false;
      patch.underlineStyle = undefined;
      patch.underlineColor = undefined;
    } else {
      patch.underline = true;
      patch.underlineStyle = uStyleSel.value as UnderlineStyle;
      patch.underlineColor = uAuto.input.checked ? undefined : uColorIn.value;
    }
    return patch;
  };

  const handle: FontDialogHandle = { close: shell.close };
  cancel.addEventListener("click", shell.close);
  apply.addEventListener("click", () => { opts.onApply(read()); shell.close(); });

  refresh();
  return handle;
}
