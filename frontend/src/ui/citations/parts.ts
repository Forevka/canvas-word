// What the dialogs for citations share: their look, and how a source is shown in a list.
import { creators, surname, type Source } from "@cw/shared";
import { readPref, writePref } from "../prefs";
import { say } from "../../texts/en/sources";

export const CSS = `
.cw-cite-backdrop{position:fixed;inset:0;z-index:1100;}
.cw-cite-modal{box-sizing:border-box;width:min(460px,calc(100vw - 16px));max-height:min(680px,calc(100vh - 90px));max-height:min(680px,calc(100dvh - 90px));display:flex;flex-direction:column;background:#fff;border:1px solid #d0d5dd;border-radius:10px;
  box-shadow:0 12px 40px rgba(0,0,0,.24);font:13px/1.45 system-ui,Segoe UI,Arial,sans-serif;color:#201f1e;overflow:hidden;}
.cw-cite-modal.wide{width:min(680px,calc(100vw - 16px));}
.cw-cite-modal *{box-sizing:border-box;}
.cw-cite-modal [hidden]{display:none!important;}
.cw-cite-head{display:flex;align-items:center;gap:8px;padding:11px 14px;border-bottom:1px solid #e6e8eb;}
.cw-cite-head h2{margin:0;font-size:14px;font-weight:600;flex:1 1 auto;}
.cw-cite-x{border:none;background:transparent;font-size:20px;line-height:1;cursor:pointer;color:#605e5c;width:28px;height:28px;border-radius:6px;}
.cw-cite-body{padding:12px 14px;overflow:auto;display:flex;flex-direction:column;gap:10px;min-height:0;}
.cw-cite-foot{display:flex;flex-wrap:wrap;align-items:center;gap:8px;padding:10px 14px;border-top:1px solid #e6e8eb;}
.cw-cite-foot .spacer{flex:1 1 auto;}
.cw-cite-modal input:not([type=checkbox]),.cw-cite-modal select,.cw-cite-modal textarea{width:100%;min-width:0;height:32px;border:1px solid #c8c6c4;border-radius:6px;padding:0 9px;font:inherit;color:inherit;background:#fff;}
.cw-cite-modal textarea{height:150px;padding:8px 9px;resize:vertical;font:12px/1.45 Consolas,Menlo,monospace;}
.cw-cite-modal :is(input,select,textarea,button,summary):focus-visible{outline:2px solid #2b579a;outline-offset:1px;}
.cw-cite-btn{height:32px;padding:0 13px;border:1px solid #c8c6c4;border-radius:6px;background:#fff;color:#3c4043;font:inherit;font-weight:600;cursor:pointer;white-space:nowrap;}
.cw-cite-btn:hover:not(:disabled){background:#f3f4f6;}
.cw-cite-btn:disabled{opacity:.5;cursor:default;}
.cw-cite-btn.primary{background:#2b579a;border-color:#2b579a;color:#fff;}
.cw-cite-btn.danger{color:#a4262c;}
.cw-cite-link{border:none;background:none;padding:4px 6px;font:inherit;color:#2b579a;cursor:pointer;border-radius:4px;white-space:nowrap;}
.cw-cite-link:hover{background:#eef3fb;}
.cw-cite-link.danger{color:#a4262c;}
.cw-cite-list{display:flex;flex-direction:column;gap:1px;flex-shrink:0;}
.cw-cite-list h3{margin:6px 0 2px;font-size:11.5px;font-weight:600;color:#5f6368;}
.cw-cite-row{display:flex;align-items:center;gap:8px;padding:7px 8px;border-radius:7px;}
.cw-cite-row.pick{cursor:pointer;}
.cw-cite-row.sel,.cw-cite-row.pick:hover{background:#eef3fb;}
.cw-cite-row .what{flex:1 1 auto;min-width:0;}
.cw-cite-row .title{font-weight:600;overflow:hidden;text-overflow:ellipsis;display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical;}
.cw-cite-row .meta,.cw-cite-note{color:#5f6368;font-size:12px;}
.cw-cite-row .meta{overflow:hidden;text-overflow:ellipsis;white-space:nowrap;}
.cw-cite-row .acts{display:flex;flex:0 0 auto;}
.cw-cite-chosen{border:1px solid #d8dce2;border-radius:8px;padding:8px 10px;display:flex;flex-direction:column;gap:8px;}
.cw-cite-chosen .top{display:flex;align-items:center;gap:6px;}
.cw-cite-chosen .top .name{flex:1 1 auto;min-width:0;font-weight:600;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;}
.cw-cite-grid{display:grid;grid-template-columns:repeat(6,minmax(0,1fr));gap:9px 10px;}
.cw-cite-field{display:flex;flex-direction:column;gap:3px;grid-column:span 6;}
.cw-cite-field.half{grid-column:span 3;}
.cw-cite-field.third{grid-column:span 2;}
.cw-cite-field>label,.cw-cite-field>.label{font-size:12px;color:#5f6368;display:flex;align-items:center;min-height:20px;}
.cw-cite-field .cw-cite-link{padding:0 5px;margin-left:auto;font-size:12px;}
.cw-cite-with{display:flex;gap:6px;}
.cw-cite-people{display:flex;flex-direction:column;gap:6px;}
.cw-cite-people .person{display:flex;gap:6px;}
.cw-cite-people .add{display:flex;gap:4px;}
.cw-cite-people .add .cw-cite-link{margin-left:0;}
.cw-cite-check{display:flex;align-items:center;gap:7px;cursor:pointer;}
.cw-cite-check input{width:16px;height:16px;margin:0;}
.cw-cite-says{background:#f6f7f9;border-radius:7px;padding:8px 10px;overflow-wrap:anywhere;}
.cw-cite-says .cw-cite-note{display:block;margin-bottom:2px;}
.cw-cite-bar{display:flex;flex-wrap:wrap;gap:8px;align-items:center;}
.cw-cite-bar>.grow{flex:1 1 180px;}
.cw-cite-bar>select{flex:0 1 220px;width:auto;}
.cw-cite-warn{background:#fdf3e7;border-radius:7px;padding:8px 10px;display:flex;flex-wrap:wrap;align-items:center;gap:8px;}
.cw-cite-warn>span{flex:1 1 200px;}
.cw-cite-error{color:#a4262c;}
.cw-cite-modal details>summary{cursor:pointer;color:#2b579a;padding:4px 0;}
.cw-cite-modal details>.cw-cite-grid{margin-top:6px;}
@media (max-width:520px){
.cw-cite-row{flex-wrap:wrap;}
.cw-cite-row .what{flex-basis:100%;}
.cw-cite-row .acts{margin-left:-6px;}
.cw-cite-modal input:not([type=checkbox]),.cw-cite-modal select,.cw-cite-modal textarea{font-size:16px;}
}
:root[data-theme="dark"] .cw-cite-modal{background:#26282c;color:#e6e6e6;border-color:#4a4a4a;}
:root[data-theme="dark"] .cw-cite-head,:root[data-theme="dark"] .cw-cite-foot,:root[data-theme="dark"] .cw-cite-chosen{border-color:#4a4a4a;}
:root[data-theme="dark"] .cw-cite-x,:root[data-theme="dark"] .cw-cite-row .meta,:root[data-theme="dark"] .cw-cite-note,:root[data-theme="dark"] .cw-cite-list h3,:root[data-theme="dark"] .cw-cite-field>label,:root[data-theme="dark"] .cw-cite-field>.label{color:#a5abb3;}
:root[data-theme="dark"] .cw-cite-modal input:not([type=checkbox]),:root[data-theme="dark"] .cw-cite-modal select,:root[data-theme="dark"] .cw-cite-modal textarea,:root[data-theme="dark"] .cw-cite-says{background:#1e1f22;border-color:#4a4a4a;}
:root[data-theme="dark"] .cw-cite-btn:not(.primary){background:#2a2c30;color:#e6e6e6;border-color:#4a4a4a;}
:root[data-theme="dark"] .cw-cite-btn.danger,:root[data-theme="dark"] .cw-cite-link.danger,:root[data-theme="dark"] .cw-cite-error{color:#f1998e;}
:root[data-theme="dark"] .cw-cite-link,:root[data-theme="dark"] .cw-cite-modal details>summary{color:#8ab4f8;}
:root[data-theme="dark"] .cw-cite-row.sel,:root[data-theme="dark"] .cw-cite-row.pick:hover,:root[data-theme="dark"] .cw-cite-link:hover{background:#2a3f5f;}
:root[data-theme="dark"] .cw-cite-warn{background:#3b3022;}
`;

export const el = <K extends keyof HTMLElementTagNameMap>(tag: K, cls?: string, ...content: (Node | string)[]): HTMLElementTagNameMap[K] => {
  const e = document.createElement(tag);
  if (cls) e.className = cls;
  e.append(...content);
  return e;
};

export const button = (label: string, onClick: () => void, cls = "cw-cite-btn"): HTMLButtonElement => {
  const b = el("button", cls, label);
  b.type = "button";
  b.addEventListener("click", onClick);
  return b;
};
export const link = (label: string, onClick: () => void, danger = false): HTMLButtonElement => button(label, onClick, `cw-cite-link${danger ? " danger" : ""}`);

let ids = 0;
/** A control with its label over it. */
export function field(label: string, control: HTMLElement, size = ""): HTMLDivElement {
  const l = el("label", undefined, label);
  control.id = l.htmlFor = `cw-cite-field-${++ids}`;
  return el("div", `cw-cite-field ${size}`, l, control);
}

export const check = (label: string, checked: boolean): { row: HTMLLabelElement; input: HTMLInputElement } => {
  const input = el("input");
  input.type = "checkbox";
  input.checked = checked;
  return { row: el("label", "cw-cite-check", input, label), input };
};

/** Ticked until the user unticks it, and as they left it from then on: what is cited once is
 *  often cited again. */
export const keepCheck = (): ReturnType<typeof check> => {
  const keep = check(say("sources.keepInMyLibrary"), readPref("cw-cite-keep", ["no"]) === null);
  keep.input.addEventListener("change", () => writePref("cw-cite-keep", keep.input.checked ? "yes" : "no"));
  return keep;
};

/** "Smith, Jones & Lee (2020)": who and when, to know a source by. */
export function shortName(s: Source): string {
  const names = creators(s).names.map(surname).filter(Boolean);
  const who = names.length > 3 ? say("sources.etAl", { first: names[0]! }) : names.length > 1 ? say("sources.namesAnd", { names: names.slice(0, -1).join(", "), last: names[names.length - 1]! }) : names[0];
  const title = s.title && s.title.length > 40 ? `${s.title.slice(0, 38).trimEnd()}…` : s.title;
  return `${who ?? title ?? s.URL ?? s.tag} (${s.year ?? say("sources.noDate")})`;
}

/** A source in a list. */
export function sourceRow(s: Source, more = ""): HTMLDivElement {
  const title = el("div", "title", s.title ?? s.URL ?? s.DOI ?? say("sources.noTitle"));
  const meta = el("div", "meta", [shortName(s), s.containerTitle, more].filter(Boolean).join(" · "));
  return el("div", "cw-cite-row", el("div", "what", title, meta));
}
