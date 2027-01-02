// The letter of one recipient after the other, over the editor. The document isn't changed,
// so nobody else who has it open sees anything of it.

import type { Document } from "@cw/shared";
import type { Editor } from "../index";
import { injectCssOnce } from "../ui/styles";
import type { SurfaceManager } from "../ui/surfaceManager";
import { button, input, make } from "./dom";
import { say } from "../texts/en/mailMerge";
import { ENGLISH, textLocale } from "../texts/texts";

const CSS = `
.wordcanvas-root:has(> .cw-mmp){position:relative;}
.cw-mmp{position:absolute;inset:0;display:flex;flex-direction:column;background:#fff;color:#201f1e;font:13px/1.4 system-ui,"Segoe UI",Arial,sans-serif;}
.cw-mmp header{flex:0 0 auto;display:flex;flex-wrap:wrap;align-items:center;gap:8px;padding:8px 12px;border-bottom:1px solid #e1dfdd;}
.cw-mmp h2{margin:0;flex:1 1 140px;font-size:14px;}
.cw-mmp button{min-height:30px;padding:0 12px;border:1px solid #d0d4d9;border-radius:6px;background:#fff;font:inherit;color:inherit;cursor:pointer;}
.cw-mmp button.primary{border-color:#2b579a;background:#2b579a;color:#fff;}
.cw-mmp button:disabled{opacity:.5;cursor:default;}
.cw-mmp input{width:58px;min-height:30px;box-sizing:border-box;border:1px solid #c8c6c4;border-radius:6px;padding:0 6px;font:inherit;color:inherit;background:#fff;}
.cw-mmp label{display:flex;align-items:center;gap:6px;}
.cw-mmp-pages{flex:1 1 auto;min-height:0;position:relative;overflow:auto;background:#e8eaed;}
:root[data-theme="dark"] .cw-mmp{background:#26282c;color:#e6e6e6;}
:root[data-theme="dark"] .cw-mmp header{border-color:#3a3a3a;}
:root[data-theme="dark"] .cw-mmp :is(button:not(.primary),input){background:#33363b;border-color:#4a4a4a;}
:root[data-theme="dark"] .cw-mmp-pages{background:#1b1c1f;}`;

export interface PreviewDeps {
  root: HTMLElement;
  surfaces: SurfaceManager;
  /** How many letters there are. */
  count: number;
  /** The one with this number, from 0, of the document as it is now. */
  letter(n: number): Document;
  mount(host: HTMLElement, doc: Document): Editor;
  finish(): void;
  onClose(): void;
}

export interface PreviewView {
  /** The document was changed, by somebody else. */
  refresh(): void;
  close(): void;
}

export function openPreview(d: PreviewDeps): PreviewView {
  injectCssOnce("cw-mmp-css", CSS);
  const view = make("section", "cw-mmp");
  view.setAttribute("role", "dialog");
  view.setAttribute("aria-label", say("mailMerge.previewOfTheLetters"));
  view.lang = textLocale() === ENGLISH ? "en" : textLocale();
  const number = input("number", say("mailMerge.letter"), "1");
  number.min = "1";
  number.max = String(d.count);
  number.addEventListener("change", () => show(Number(number.value) - 1));
  const previous = button(say("mailMerge.previous"), () => show(at - 1), "", say("mailMerge.theLetterBefore"));
  const next = button(say("common.next"), () => show(at + 1), "", say("mailMerge.theNextLetter"));
  const pages = make("div", "cw-mmp-pages");
  view.append(
    make("header", "", make("h2", "", say("mailMerge.preview")), previous, make("label", "", say("mailMerge.letter"), number, say("mailMerge.of", { all: d.count })), next,
      button(say("mailMerge.finish"), () => {
        close();
        d.finish();
      }, "primary", say("mailMerge.makeTheLettersAsWordOr")),
      button(say("common.close"), () => close(), "", say("mailMerge.backToTheDocumentWhichHas"))),
    pages,
  );
  const below = [...d.root.children] as HTMLElement[];
  d.root.append(view);
  for (const e of below) e.inert = true;

  let at = 0;
  let editor: Editor | undefined;
  function show(n: number): void {
    at = Math.min(d.count - 1, Math.max(0, Number.isInteger(n) ? n : at));
    number.value = String(at + 1);
    previous.disabled = at === 0;
    next.disabled = at === d.count - 1;
    const doc = d.letter(at);
    const zoom = editor?.getZoom();
    const top = pages.scrollTop;
    editor?.destroy();
    pages.replaceChildren();
    editor = d.mount(pages, doc);
    const widest = Math.max(...editor.getLayoutTree().pages.map((p) => p.widthPx));
    if (zoom !== undefined) editor.setZoom(zoom);
    else if (pages.clientWidth < widest + 24) editor.setZoom(Math.max(0.3, (pages.clientWidth - 16) / widest));
    pages.scrollTop = top;
  }
  show(0);

  let closed = false;
  const close = (): void => {
    if (closed) return;
    closed = true;
    for (const e of below) e.inert = false;
    surface.release(); // now that the text can have the focus again
    editor?.destroy();
    view.remove();
    d.onClose();
  };
  const surface = d.surfaces.open({ el: view, close, kind: "dialog" });
  (next.disabled ? number : next).focus({ preventScroll: true });
  return { refresh: () => show(at), close };
}
