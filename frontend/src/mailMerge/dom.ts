// What the mail merge dialogs are made of.

import { createDialogShell, type DialogShell } from "../ui/dialogShell";
import type { SurfaceManager } from "../ui/surfaceManager";

const CSS = `
.cw-mm-backdrop{position:fixed;inset:0;z-index:1100;}
.cw-mm-modal{position:fixed;box-sizing:border-box;width:min(94vw,440px);max-height:calc(100dvh - 90px);background:#fff;border:1px solid #d0d5dd;border-radius:10px;box-shadow:0 12px 40px rgba(0,0,0,.22);
  font:13px/1.45 system-ui,"Segoe UI",Arial,sans-serif;color:#201f1e;display:flex;flex-direction:column;overflow:hidden;}
.cw-mm-modal.wide{width:min(94vw,760px);}
.cw-mm-head{display:flex;align-items:center;justify-content:space-between;padding:12px 14px 8px;}
.cw-mm-head h2{margin:0;flex:1;font-size:14px;font-weight:600;}
.cw-mm-x{border:none;background:transparent;font-size:20px;line-height:1;cursor:pointer;color:#605e5c;padding:4px 6px;}
.cw-mm-body{padding:2px 14px 10px;display:flex;flex-direction:column;gap:10px;min-height:0;overflow:auto;}
.cw-mm-foot{display:flex;flex-wrap:wrap;justify-content:flex-end;gap:8px;padding:8px 14px 12px;}
.cw-mm-modal button:not(.cw-mm-x){min-height:30px;padding:0 14px;border-radius:6px;font:inherit;cursor:pointer;border:1px solid #c8c6c4;background:#fff;color:inherit;}
.cw-mm-modal button.primary{background:#2b579a;border-color:#2b579a;color:#fff;font-weight:600;}
.cw-mm-modal button:disabled{opacity:.5;cursor:default;}
.cw-mm-modal input:not([type=checkbox],[type=radio]),.cw-mm-modal select,.cw-mm-modal textarea{box-sizing:border-box;min-height:30px;border:1px solid #c8c6c4;border-radius:6px;padding:4px 8px;font:inherit;color:inherit;background:#fff;}
.cw-mm-modal textarea{resize:vertical;width:100%;}
.cw-mm-modal :is(input,select,textarea,button):focus-visible{outline:2px solid #2b579a;outline-offset:1px;}
.cw-mm-modal p{margin:0;}
.cw-mm-note{color:#605e5c;font-size:12px;}
.cw-mm-error{color:#a4262c;}
.cw-mm-error:empty{display:none;}
.cw-mm-row{display:flex;flex-wrap:wrap;align-items:center;gap:8px;}
.cw-mm-row label{display:flex;align-items:center;gap:6px;}
.cw-mm-grow{flex:1 1 180px;min-width:0;}
.cw-mm-stack{display:flex;flex-direction:column;gap:4px;}
.cw-mm-modal fieldset{border:none;margin:0;padding:0;display:flex;flex-direction:column;gap:4px;}
.cw-mm-modal legend{padding:0 0 4px;font-weight:600;}
.cw-mm-modal fieldset label{display:flex;align-items:center;gap:6px;min-height:24px;}
.cw-mm-grid{flex:1 1 auto;min-height:150px;max-height:46vh;overflow:auto;border:1px solid #e1dfdd;border-radius:6px;}
.cw-mm-grid table{border-collapse:separate;border-spacing:0;width:100%;}
.cw-mm-grid :is(th,td){padding:0;border-right:1px solid #edebe9;border-bottom:1px solid #edebe9;}
.cw-mm-grid :is(th,td):first-child{width:34px;text-align:center;}
.cw-mm-grid thead th{position:sticky;top:0;z-index:1;background:#f3f2f1;}
.cw-mm-modal .cw-mm-grid input[type=text]{display:block;width:100%;min-width:104px;border:none;border-radius:0;background:transparent;}
.cw-mm-grid thead input[type=text]{font-weight:600;}
.cw-mm-grid tr.off input[type=text]{color:#a19f9d;}
.cw-mm-bar{height:6px;border-radius:3px;background:#e1dfdd;overflow:hidden;}
.cw-mm-bar div{height:100%;width:0;background:#2b579a;}
:root[data-theme="dark"] .cw-mm-modal{background:#26282c;color:#e6e6e6;border-color:#4a4a4a;}
:root[data-theme="dark"] .cw-mm-modal :is(input:not([type=checkbox],[type=radio]),select,textarea){background:#1e1f22;border-color:#4a4a4a;}
:root[data-theme="dark"] .cw-mm-modal button:not(.cw-mm-x,.primary){background:#2a2c30;border-color:#4a4a4a;}
:root[data-theme="dark"] .cw-mm-modal button.primary{background:#3d6ba5;border-color:#3d6ba5;}
:root[data-theme="dark"] .cw-mm-grid,:root[data-theme="dark"] .cw-mm-grid :is(th,td){border-color:#3a3a3a;}
:root[data-theme="dark"] .cw-mm-grid thead th{background:#33363b;}
:root[data-theme="dark"] .cw-mm-note,:root[data-theme="dark"] .cw-mm-x{color:#aab3c0;}
:root[data-theme="dark"] .cw-mm-error{color:#ff8a80;}
:root[data-theme="dark"] .cw-mm-bar{background:#4a4a4a;}`;

export const openDialog = (surfaces: SurfaceManager, title: string, onClose?: () => void): DialogShell =>
  createDialogShell({ surfaces, prefix: "cw-mm", cssId: "cw-mm-css", css: CSS, title, ...(onClose ? { onClose } : {}) });

export function make<K extends keyof HTMLElementTagNameMap>(tag: K, cls = "", ...children: (Node | string)[]): HTMLElementTagNameMap[K] {
  const e = document.createElement(tag);
  if (cls) e.className = cls;
  e.append(...children);
  return e;
}

export function button(text: string, onClick: () => void, cls = "", title = ""): HTMLButtonElement {
  const b = make("button", cls, text);
  b.type = "button";
  if (title) b.title = title;
  b.addEventListener("click", onClick);
  return b;
}

export function input(type: string, label = "", value = ""): HTMLInputElement {
  const i = make("input");
  i.type = type;
  i.value = value;
  if (label) i.setAttribute("aria-label", label);
  return i;
}

export function select<T extends string>(label: string, options: readonly (readonly [T, string])[], value: T): Omit<HTMLSelectElement, "value"> & { value: T } {
  const s = make("select");
  s.setAttribute("aria-label", label);
  s.append(...options.map(([v, text]) => new Option(text, v)));
  s.value = value;
  return s as Omit<HTMLSelectElement, "value"> & { value: T };
}
