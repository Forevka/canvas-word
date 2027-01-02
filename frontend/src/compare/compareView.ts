// What a comparison found, over the whole editor: both versions in one read-only document
// with a list of the changes beside it. The document in the editor stays as it is.

import type { Comparison, DocSelection, Document } from "@cw/shared";
import type { Editor } from "../index";
import type { LayoutTree } from "../layout/layoutTree";
import { injectCssOnce } from "../ui/styles";
import type { SurfaceManager } from "../ui/surfaceManager";
import { describeChanges } from "./describe";
import { COMPARE_COLORS, drawComparison, type ComparisonDrawing } from "./draw";
import { say } from "../texts/en/compare";
import { ENGLISH, textLocale } from "../texts/texts";

const CSS = `
.wordcanvas-root:has(> .cw-cmp){position:relative;}
.cw-cmp{position:absolute;inset:0;display:flex;flex-direction:column;background:#fff;color:#201f1e;font:13px/1.4 system-ui,"Segoe UI",Arial,sans-serif;container-type:inline-size;}
.cw-cmp-head{flex:0 0 auto;display:flex;flex-wrap:wrap;align-items:center;gap:8px;padding:8px 12px;border-bottom:1px solid #e1dfdd;}
.cw-cmp-title{flex:1 1 220px;min-width:0;}
.cw-cmp-title h2{margin:0;font-size:14px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;}
.cw-cmp-title p{margin:0;color:#605e5c;font-size:12px;}
.cw-cmp-title del{color:${COMPARE_COLORS.del};}
.cw-cmp-title del,.cw-cmp-title ins{text-decoration:none;}
.cw-cmp-title ins{color:${COMPARE_COLORS.ins};}
.cw-cmp button{font:inherit;color:inherit;cursor:pointer;}
.cw-cmp-head button{min-height:30px;padding:0 12px;border:1px solid #d0d4d9;border-radius:6px;background:#fff;}
.cw-cmp-head button.primary{border-color:#1a73e8;background:#1a73e8;color:#fff;}
.cw-cmp-head button:disabled{opacity:.5;cursor:default;}
.cw-cmp-steps{display:flex;align-items:center;gap:6px;}
.cw-cmp-main{flex:1 1 auto;min-height:0;display:flex;}
.cw-cmp-pages{flex:1 1 auto;min-width:0;position:relative;overflow:auto;background:#e8eaed;}
.cw-cmp-list{flex:0 0 300px;overflow-y:auto;border-left:1px solid #e1dfdd;margin:0;padding:0;list-style:none;}
.cw-cmp-list li{border-bottom:1px solid #f0eeee;content-visibility:auto;contain-intrinsic-size:auto 58px;}
.cw-cmp-list button{display:block;width:100%;padding:8px 12px 8px 10px;border:none;border-left:4px solid var(--kind);background:transparent;text-align:left;overflow-wrap:anywhere;}
.cw-cmp-list button:hover{background:#f5f7fa;}
.cw-cmp-list button[aria-current]{background:#fef3dc;}
.cw-cmp-list .kind{color:#605e5c;font-size:12px;}
.cw-cmp-list span,.cw-cmp-list del,.cw-cmp-list ins{display:-webkit-box;-webkit-box-orient:vertical;-webkit-line-clamp:4;overflow:hidden;}
.cw-cmp-list del{color:${COMPARE_COLORS.del};}
.cw-cmp-list ins{color:${COMPARE_COLORS.ins};text-decoration:none;}
.cw-cmp-none{padding:16px 12px;color:#605e5c;}
@container (max-width:700px){
.cw-cmp-main{flex-direction:column;}
.cw-cmp-list{flex:0 0 34%;border-left:none;border-top:1px solid #e1dfdd;}
}
:root[data-theme="dark"] .cw-cmp{background:#26282c;color:#e6e6e6;}
:root[data-theme="dark"] .cw-cmp-head,:root[data-theme="dark"] .cw-cmp-list,:root[data-theme="dark"] .cw-cmp-list li{border-color:#3a3a3a;}
:root[data-theme="dark"] .cw-cmp-head button:not(.primary){background:#33363b;border-color:#4a4a4a;}
:root[data-theme="dark"] .cw-cmp-list button:hover{background:#33363b;}
:root[data-theme="dark"] .cw-cmp-list button[aria-current]{background:#4d4020;}
:root[data-theme="dark"] .cw-cmp-title p,:root[data-theme="dark"] .cw-cmp-list .kind,:root[data-theme="dark"] .cw-cmp-none{color:#aab3c0;}
:root[data-theme="dark"] .cw-cmp del{color:#ff8a80;}
:root[data-theme="dark"] .cw-cmp ins{color:#81c995;}
:root[data-theme="dark"] .cw-cmp-pages{background:#1b1c1f;}`;

export interface CompareViewDeps {
  /** The editor's root, which the view covers. */
  root: HTMLElement;
  surfaces: SurfaceManager;
  comparison: Comparison;
  /** What the versions are called. */
  before: string;
  after: string;
  /** An editor on the document, for looking only. */
  mount(host: HTMLElement, doc: Document, onSelectionChange: (selection: DocSelection | null) => void): Editor;
  /** Save it as a Word file with tracked changes. */
  download(): Promise<void>;
  /** The same the other way round. */
  swap(): void;
  onClose(): void;
}

export const countOf = (n: number): string => say("compare.changes", { n });

export function openCompareView(d: CompareViewDeps): { close(): void } {
  injectCssOnce("cw-cmp-css", CSS);
  const make = <K extends keyof HTMLElementTagNameMap>(tag: K, cls = "", text = ""): HTMLElementTagNameMap[K] => {
    const e = document.createElement(tag);
    if (cls) e.className = cls;
    if (text) e.textContent = text;
    return e;
  };
  const button = (text: string, title: string, onClick: () => void): HTMLButtonElement => {
    const b = make("button", "", text);
    b.type = "button";
    b.title = title;
    b.addEventListener("click", onClick);
    return b;
  };
  const { changes, doc } = d.comparison;

  const view = make("section", "cw-cmp");
  view.setAttribute("role", "dialog");
  view.setAttribute("aria-label", say("compare.documents"));
  view.lang = textLocale() === ENGLISH ? "en" : textLocale();
  const head = make("header", "cw-cmp-head");
  const title = make("div", "cw-cmp-title");
  const names = make("p");
  names.append(make("del", "", d.before), " → ", make("ins", "", d.after));
  title.append(make("h2", "", changes.length === 0 ? say("compare.noDifferences") : countOf(changes.length)), names);

  const steps = make("div", "cw-cmp-steps");
  const position = make("span");
  position.setAttribute("aria-live", "polite");
  const previous = button(say("compare.previous"), say("compare.previousHint"), () => go(current <= 0 ? changes.length - 1 : current - 1));
  const next = button(say("compare.next"), say("compare.nextHint"), () => go((current + 1) % changes.length));
  steps.append(previous, position, next);
  const save = button(say("compare.download"), say("compare.downloadHint"), () => {
    save.disabled = true;
    void d.download().finally(() => (save.disabled = false));
  });
  save.className = "primary";
  const swap = button(say("compare.swap"), say("compare.swapHint"), d.swap);
  const closeBtn = button(say("common.close"), say("compare.closeHint"), () => close());
  head.append(title, ...(changes.length > 0 ? [steps, swap, save] : []), closeBtn);

  const main = make("div", "cw-cmp-main");
  const pages = make("div", "cw-cmp-pages");
  const list = make("ol", "cw-cmp-list");
  const items = describeChanges(d.comparison).map((text, i) => {
    const item = make("button");
    item.type = "button";
    const kind = changes[i]!.kind;
    item.style.setProperty("--kind", { insert: COMPARE_COLORS.ins, delete: COMPARE_COLORS.del, replace: COMPARE_COLORS.ins, move: COMPARE_COLORS.move, format: COMPARE_COLORS.format, other: COMPARE_COLORS.format }[kind]);
    item.append(make("span", "kind", [text.title, text.where].filter(Boolean).join(" ")));
    if (text.before && kind !== "move") item.append(make("del", "", text.before));
    if (text.after) item.append(kind === "insert" || kind === "replace" ? make("ins", "", text.after) : make("span", "", text.after));
    if (text.detail) item.append(make("span", "kind", text.detail));
    item.addEventListener("click", () => go(i));
    const li = make("li");
    li.append(item);
    list.append(li);
    return item;
  });
  if (changes.length === 0) list.append(make("li", "cw-cmp-none", say("compare.same")));
  main.append(pages, list);
  view.append(head, main);
  const below = [...d.root.children] as HTMLElement[];
  d.root.append(view);
  for (const e of below) e.inert = true;

  let current = -1;
  let drawing: ComparisonDrawing | undefined;
  const editor = d.mount(pages, doc, (sel) => {
    // A click on a change in the text picks it in the list.
    if (!sel) return;
    const at = sel.focus;
    const hit = d.comparison.marks.find((m) => "start" in m && m.blockId === at.blockId && m.start <= at.offset && at.offset <= m.end);
    if (hit && hit.change !== current) pick(hit.change);
  });
  const draw = (tree: LayoutTree): ComparisonDrawing["decorations"] => (drawing = drawComparison(d.comparison, tree, current)).decorations;
  editor.drawReview(draw);
  const widest = Math.max(...editor.getLayoutTree().pages.map((p) => p.widthPx));
  if (pages.clientWidth < widest + 24) editor.setZoom(Math.max(0.3, (pages.clientWidth - 16) / widest));

  const pick = (i: number): void => {
    items[current]?.removeAttribute("aria-current");
    current = i;
    items[i]!.setAttribute("aria-current", "true");
    items[i]!.scrollIntoView({ block: "nearest" });
    position.textContent = say("compare.position", { at: i + 1, all: changes.length });
    editor.drawReview(draw);
  };
  function go(i: number): void {
    pick(i);
    const place = drawing?.places[i];
    if (place) editor.revealRect(place);
  }

  let closed = false;
  const close = (): void => {
    if (closed) return;
    closed = true;
    for (const e of below) e.inert = false;
    surface.release(); // now that the text can have the focus again
    editor.destroy();
    view.remove();
    d.onClose();
  };
  const surface = d.surfaces.open({ el: view, close, kind: "dialog" });
  if (changes.length > 0) go(0);
  (changes.length > 0 ? next : closeBtn).focus({ preventScroll: true });
  return { close };
}
