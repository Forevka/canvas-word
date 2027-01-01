// Table-style editor pane — edits a TableStyle one conditional part at a time
// (whole table, header row, banded rows, …): fill, borders, and basic text
// formatting per part. Pure presentation: read() returns the TableStyle; the
// Style Manager dispatches upsertTableStyle and renders the live {kind:"tableSample"}.

import type { CellBorder, CellBorders, TableCond, TableCondProps, TableStyle } from "@cw/shared";
import { injectCssOnce } from "./styles";
import { say } from "../texts/en/styleEditor";
import { borderLineName } from "./borderLines";

export interface TableStyleController {
  read(): TableStyle;
  onChange(cb: () => void): void;
  dispose(): void;
}

export interface TableStyleEditorInit {
  style: TableStyle;
  isNew: boolean;
}

// The parts we expose (corners omitted for simplicity; they still round-trip).
const PARTS = [
  "wholeTable", "firstRow", "lastRow", "firstCol", "lastCol",
  "band1Horz", "band2Horz", "band1Vert", "band2Vert",
] as const satisfies readonly TableCond[];

const BORDER_STYLES: NonNullable<CellBorder["style"]>[] = ["single", "double", "dashed", "dotted"];

const CSS = `
.cw-te{display:flex;flex-direction:column;gap:14px;}
.cw-te-field{display:flex;flex-direction:column;gap:4px;}
.cw-te-field>label{font-size:11px;color:#5f6368;}
.cw-te-field input,.cw-te-field select{height:30px;border:1px solid #d0d4d9;border-radius:6px;padding:0 8px;font:13px Arial,sans-serif;background:#fff;}
.cw-te-row{display:flex;gap:8px;flex-wrap:wrap;}
.cw-te-row>*{flex:1 1 0;min-width:84px;}
.cw-te-h3{margin:0;font-size:11px;text-transform:uppercase;letter-spacing:.06em;color:#80868b;font-weight:600;}
.cw-te-btns{display:flex;gap:6px;flex-wrap:wrap;}
.cw-te-btn{height:28px;padding:0 10px;border:1px solid #d0d4d9;border-radius:6px;background:#fff;cursor:pointer;font-size:12px;color:#3c4043;}
.cw-te-btn:hover{background:#f1f3f4;}
.cw-te-color{display:flex;align-items:center;gap:6px;}
.cw-te-color input[type=color]{width:34px;height:30px;border:1px solid #d0d4d9;border-radius:6px;padding:0;cursor:pointer;}
.cw-te-chk{display:flex;align-items:center;gap:7px;font-size:12px;color:#3c4043;}`;

const el = <K extends keyof HTMLElementTagNameMap>(tag: K, cls?: string, text?: string): HTMLElementTagNameMap[K] => {
  const e = document.createElement(tag);
  if (cls) e.className = cls;
  if (text !== undefined) e.textContent = text;
  return e;
};
const field = (label: string, control: HTMLElement): HTMLElement => {
  const w = el("div", "cw-te-field");
  w.append(el("label", undefined, label), control);
  w.querySelector("input, select")?.setAttribute("aria-label", label);
  return w;
};
const option = (sel: HTMLSelectElement, value: string, label: string): void => {
  const o = el("option"); o.value = value; o.textContent = label; sel.append(o);
};
const toHex = (c: string | undefined, fallback: string): string => (c && /^#[0-9a-f]{6}$/i.test(c) ? c : fallback);

export function mountTableStyleEditor(host: HTMLElement, init: TableStyleEditorInit): TableStyleController {
  injectCssOnce("cw-te-styles", CSS);
  // Deep clone so edits don't mutate the document's style before Apply.
  const style: TableStyle = {
    id: init.style.id,
    name: init.style.name,
    conds: structuredClone(init.style.conds),
    ...(init.style.basedOn ? { basedOn: init.style.basedOn } : {}),
    ...(init.style.rowBandSize !== undefined ? { rowBandSize: init.style.rowBandSize } : {}),
    ...(init.style.colBandSize !== undefined ? { colBandSize: init.style.colBandSize } : {}),
  };
  let onChangeCb: () => void = () => {};
  const fire = (): void => onChangeCb();
  let part: TableCond = "wholeTable";

  const root = el("div", "cw-te");

  const nameInput = el("input");
  nameInput.type = "text";
  nameInput.value = style.name;
  nameInput.disabled = !init.isNew;
  nameInput.addEventListener("input", () => { style.name = nameInput.value; fire(); });
  root.append(field(init.isNew ? say("styleEditor.styleName") : say("styleEditor.styleId"), nameInput));

  const partSel = el("select");
  for (const c of PARTS) option(partSel, c, say(`styleEditor.${c}`));
  partSel.value = "wholeTable";
  root.append(field(say("styleEditor.editingPart"), partSel));

  root.append(el("h3", "cw-te-h3", say("styleEditor.formatting")));
  const formHost = el("div", "cw-te");
  root.append(formHost);
  host.append(root);

  const cur = (): TableCondProps => (style.conds[part] ??= {});

  const buildForm = (): void => {
    formHost.replaceChildren();
    const props = cur();

    // -- Fill --
    const fillWrap = el("div", "cw-te-color");
    const fill = el("input");
    fill.type = "color";
    fill.value = toHex(props.shading, "#d9e2f3");
    fill.addEventListener("input", () => { props.shading = fill.value; fire(); });
    const fillBtn = el("button", "cw-te-btn", say("styleEditor.applyFill"));
    fillBtn.type = "button";
    fillBtn.addEventListener("click", () => { props.shading = fill.value; fire(); });
    const noFill = el("button", "cw-te-btn", say("styleEditor.noFill"));
    noFill.type = "button";
    noFill.addEventListener("click", () => { delete props.shading; fire(); });
    fillWrap.append(fill, fillBtn, noFill);
    formHost.append(field(say("styleEditor.fill"), fillWrap));

    // -- Borders --
    const bColor = el("input"); bColor.type = "color"; bColor.value = "#000000";
    const bWidth = el("input"); bWidth.type = "number"; bWidth.min = "0.25"; bWidth.max = "6"; bWidth.step = "0.25"; bWidth.value = "1";
    const bStyle = el("select");
    for (const s of BORDER_STYLES) option(bStyle, s, borderLineName(s));
    const bRow = el("div", "cw-te-row");
    bRow.append(field(say("styleEditor.borderColor"), bColor), field(say("styleEditor.widthPx"), bWidth), field(say("styleEditor.line"), bStyle));
    formHost.append(bRow);

    const spec = (): CellBorder => ({ color: bColor.value, widthPx: Number(bWidth.value) || 1, style: bStyle.value as NonNullable<CellBorder["style"]> });
    const setEdges = (edges: (keyof CellBorders)[]): void => {
      const b: CellBorders = {};
      for (const e of edges) b[e] = spec();
      props.borders = b;
      fire();
    };
    const btns = el("div", "cw-te-btns");
    const mk = (label: string, on: () => void): void => {
      const b = el("button", "cw-te-btn", label);
      b.type = "button"; b.addEventListener("click", on);
      btns.append(b);
    };
    mk(say("styleEditor.allEdges"), () => setEdges(["top", "right", "bottom", "left"]));
    mk(say("common.bottom"), () => setEdges(["bottom"]));
    mk(say("common.top"), () => setEdges(["top"]));
    mk(say("styleEditor.noBorders"), () => { delete props.borders; fire(); });
    formHost.append(field(say("styleEditor.borders"), btns));

    // -- Text --
    const boldL = el("label", "cw-te-chk");
    const bold = el("input"); bold.type = "checkbox"; bold.checked = props.char?.bold ?? false;
    bold.addEventListener("change", () => { props.char = { ...props.char, bold: bold.checked }; fire(); });
    boldL.append(bold, document.createTextNode(say("styleEditor.boldText")));

    const colorWrap = el("div", "cw-te-color");
    const tColor = el("input"); tColor.type = "color"; tColor.value = toHex(props.char?.color, "#202124");
    tColor.addEventListener("input", () => { props.char = { ...props.char, color: tColor.value }; fire(); });
    const tClear = el("button", "cw-te-btn", say("styleEditor.auto"));
    tClear.type = "button";
    tClear.addEventListener("click", () => { if (props.char) delete props.char.color; fire(); });
    colorWrap.append(tColor, tClear);

    formHost.append(field(say("styleEditor.text"), boldL), field(say("styleEditor.textColor"), colorWrap));
  };

  partSel.addEventListener("change", () => { part = partSel.value as TableCond; buildForm(); });
  buildForm();

  const slug = (s: string): string => s.trim().replace(/\s+/g, "").replace(/[^\w]/g, "") || "TableStyle";

  return {
    read: (): TableStyle => ({ ...style, id: init.isNew ? slug(nameInput.value) : style.id }),
    onChange: (cb) => { onChangeCb = cb; },
    dispose: () => { root.remove(); },
  };
}
