// Table "Borders & Shading" modal — Word's dialog of the same name, scoped to the
// current cell selection (or the caret's cell). Pure presentation: index.ts
// captures the target range and supplies the apply callbacks; edits are applied
// live (each click is its own undo step), so there's no separate OK/commit step.

import { formatUnit, lengthUnit, unitToPx } from "./units";
import type { CellBorder, CellMargin, RowProps, TableCell } from "@cw/shared";
import type { BorderEdgeFlags } from "../editor/commands";
import { createDialogShell } from "./dialogShell";
import type { SurfaceManager } from "./surfaceManager";
import { say } from "../texts/en/tableDialog";
import { borderLineName } from "./borderLines";

export type BorderStyleName = NonNullable<CellBorder["style"]> | "single";

/** Cell vertical alignment exposed in the dialog (w:vAlign). */
export type CellVAlign = NonNullable<TableCell["vAlign"]>;
/** The text-flow directions the dialog offers (w:textDirection). The model also
 *  knows the *V variants, but the editor only meaningfully exposes these three. */
export type CellTextDir = "lrTb" | "tbRl" | "btLr";
export type RowHeight = NonNullable<RowProps["height"]>;

export interface TablePropertiesInit {
  /** Seed for the border controls (from the top-left cell of the range). */
  color: string;
  widthPx: number;
  style: BorderStyleName;
  /** Current shading of the top-left cell, or null for no fill. */
  shading: string | null;
  /** Human label for the target, e.g. "4 cells" / "1 cell". */
  rangeLabel: string;
  /** Interior presets (Inside / Inside H / Inside V) only apply to a multi-cell range. */
  multiCell: boolean;
  /** Current preferred TOTAL table width, or null for "full page width". */
  tableWidth: { type: "pct" | "px"; value: number } | null;
  /** Current table alignment within the content width. */
  tableAlign: "left" | "center" | "right";
  /** Vertical alignment of the top-left cell of the range (default "top"). */
  vAlign: CellVAlign;
  /** Text direction of the top-left cell of the range (default "lrTb"). */
  textDir: CellTextDir;
  /** Anchor row's fixed/min height, or null for none. */
  rowHeight: RowHeight | null;
  /** Anchor row's "keep together" flag. */
  cantSplit: boolean;
  /** Anchor row's "repeat as header" flag. */
  repeatHeader: boolean;
  /** Table indent from the leading edge, in px (default 0). */
  tableIndentPx: number;
  /** Whether the table carries table-level default borders (w:tblBorders). */
  hasTableDefaultBorders: boolean;
  /** Table-level default shading fill (w:shd), or null for none. */
  tableDefaultShading: string | null;
  /** Table-level default cell margins (w:tblCellMar), or null for Word defaults. */
  tableDefaultCellMargin: CellMargin | null;
}

export interface TablePropertiesCallbacks {
  /** The owning editor's surface manager. */
  surfaces: SurfaceManager;
  applyBorders(spec: CellBorder | null, edges: BorderEdgeFlags): void;
  applyShading(fill: string | null): void;
  /** Set the preferred total table width (null = span the full content width). */
  applyTableWidth(width: { type: "pct" | "px"; value: number } | null): void;
  /** Set the table's horizontal alignment. */
  applyTableAlign(align: "left" | "center" | "right"): void;
  /** Set the vertical alignment of the targeted cell(s). */
  applyVAlign(vAlign: CellVAlign): void;
  /** Set the text-flow direction of the targeted cell(s). */
  applyTextDir(dir: CellTextDir): void;
  /** Set (or clear with null) the height of the targeted row(s). */
  applyRowHeight(height: RowHeight | null): void;
  /** Toggle a boolean row flag (cant-split / repeat-header) on the targeted row(s). */
  applyRowFlag(flag: "cantSplit" | "repeatHeader", on: boolean): void;
  /** Set the table indent (px) from the leading edge. */
  applyTableIndent(px: number): void;
  /** Apply (spec) or clear (null) the table-level default borders on all edges. */
  applyTableDefaultBorders(spec: CellBorder | null): void;
  /** Set (or clear with null) the table-level default shading fill. */
  applyTableDefaultShading(fill: string | null): void;
  /** Set (or clear with null) the table-level default cell margins. */
  applyTableDefaultCellMargin(margin: CellMargin | null): void;
}

export interface TablePropertiesHandle {
  close(): void;
}

const STYLES: BorderStyleName[] = ["single", "double", "dashed", "dotted"];

const TBL_CSS = `
/* Non-blocking layer: the panel floats but the document stays visible + interactive
   so border/shading edits are seen live; clicks outside don't close it. */
.cw-tbl-backdrop{position:fixed;inset:0;z-index:1100;pointer-events:none;}
.cw-tbl-modal{position:fixed;width:min(420px,94vw);max-height:88vh;display:flex;flex-direction:column;
  background:#fff;border-radius:10px;box-shadow:0 18px 56px rgba(0,0,0,.34);border:1px solid #d9dce1;
  font:13px/1.5 Arial,sans-serif;color:#202124;overflow:hidden;pointer-events:auto;}
.cw-tbl-head{display:flex;align-items:center;gap:10px;padding:11px 14px;border-bottom:1px solid #e6e8eb;background:#f7f8fa;}
.cw-tbl-head h2{margin:0;font-size:14px;font-weight:600;flex:1 1 auto;}
.cw-tbl-hint{font-size:11px;color:#9aa0a6;margin:-4px 0 2px;}
.cw-tbl-caption{font-size:11px;color:#5f6368;font-weight:600;margin:0 0 4px;}
.cw-tbl-badge{font-size:11px;font-weight:600;color:#0b57d0;background:#e8f0fe;border-radius:10px;padding:2px 9px;}
.cw-tbl-x{border:none;background:transparent;font-size:20px;line-height:1;color:#5f6368;cursor:pointer;
  width:28px;height:28px;border-radius:6px;}
.cw-tbl-x:hover{background:#e8eaed;}
.cw-tbl-body{padding:14px 16px;overflow:auto;display:flex;flex-direction:column;gap:16px;}
.cw-tbl-section-title{font-size:11px;text-transform:uppercase;letter-spacing:.05em;color:#80868b;margin:0 0 8px;}
.cw-tbl-row{display:flex;align-items:center;gap:10px;flex-wrap:wrap;}
.cw-tbl-row label{display:flex;align-items:center;gap:6px;color:#5f6368;}
.cw-tbl-spec{display:flex;align-items:center;gap:14px;flex-wrap:wrap;margin-bottom:10px;}
.cw-tbl-spec input[type=number]{width:56px;height:28px;border:1px solid #c8c6c4;border-radius:4px;padding:0 6px;}
.cw-tbl-spec select{height:28px;border:1px solid #c8c6c4;border-radius:4px;padding:0 6px;background:#fff;}
.cw-tbl-swatch{width:28px;height:28px;border:1px solid #c8c6c4;border-radius:4px;padding:0;cursor:pointer;background:#000;}
.cw-tbl-btn{height:30px;padding:0 12px;border:1px solid #d0d4d9;border-radius:6px;background:#fff;cursor:pointer;
  font-size:13px;color:#3c4043;display:inline-flex;align-items:center;gap:6px;}
.cw-tbl-btn:hover{background:#f1f3f4;}
.cw-tbl-btn:disabled{opacity:.45;cursor:default;}
.cw-tbl-btn.active{background:#e8f0fe;border-color:#1a73e8;color:#0b57d0;}
.cw-tbl-preview{width:108px;height:72px;border:1px dashed #c8c6c4;border-radius:6px;align-self:center;
  display:grid;place-items:center;background:#fff;}
.cw-tbl-preview .box{width:64px;height:40px;}
.cw-tbl-foot{display:flex;justify-content:flex-end;gap:8px;padding:11px 16px;border-top:1px solid #e6e8eb;}
.cw-tbl-foot .cw-tbl-btn.primary{border-color:#1a73e8;background:#1a73e8;color:#fff;}
.cw-tbl-foot .cw-tbl-btn.primary:hover{background:#1864cc;}`;

const el = <K extends keyof HTMLElementTagNameMap>(tag: K, cls?: string): HTMLElementTagNameMap[K] => {
  const e = document.createElement(tag);
  if (cls) e.className = cls;
  return e;
};

/** CSS border-style for a model border style name (double/dashed/dotted/solid). */
const cssBorderStyle = (s: BorderStyleName): string =>
  s === "double" ? "double" : s === "dashed" ? "dashed" : s === "dotted" ? "dotted" : "solid";

export function showTableProperties(init: TablePropertiesInit, cb: TablePropertiesCallbacks): TablePropertiesHandle {
  // Live border spec the buttons apply.
  let color = init.color;
  let widthPx = init.widthPx;
  let styleName: BorderStyleName = init.style;
  const spec = (): CellBorder => ({ color, widthPx, ...(styleName !== "single" ? { style: styleName } : {}) });

  // Apply happens live when the user clicks a preset/edge (or Apply Fill). But a
  // user who just tweaks the spec (e.g. Width=5) and clicks Done expects that to
  // take effect — so Done commits any spec/fill change they made without having
  // clicked a preset. These flags track which case we're in.
  let borderSpecTouched = false; // color/width/style changed
  let bordersApplied = false; // a preset/edge button was clicked
  let fillTouched = false; // fill color changed
  let shadingApplied = false; // Apply Fill / No Fill was clicked
  const doBorders = (s: CellBorder | null, edges: BorderEdgeFlags): void => {
    bordersApplied = true;
    cb.applyBorders(s, edges);
  };
  const doShading = (fill: string | null): void => {
    shadingApplied = true;
    cb.applyShading(fill);
  };

  const badge = el("span", "cw-tbl-badge");
  badge.textContent = init.rangeLabel;
  const shell = createDialogShell({
    surfaces: cb.surfaces,
    prefix: "cw-tbl",
    cssId: "cw-tbl-styles",
    css: TBL_CSS,
    title: say("tableDialog.bordersShading"),
    headExtras: [badge],
  });
  shell.closeBtn.title = say("tableDialog.close");
  const { body, foot } = shell;

  // ---- Borders section ----------------------------------------------------
  const bSection = el("div");
  const bTitle = el("div", "cw-tbl-section-title");
  bTitle.textContent = say("tableDialog.borders");
  bSection.appendChild(bTitle);

  // Spec controls: color, width, style + a live preview.
  const specRow = el("div", "cw-tbl-spec");
  const colorInput = el("input");
  colorInput.type = "color";
  colorInput.className = "cw-tbl-swatch";
  colorInput.value = toHexColor(color);
  colorInput.title = say("tableDialog.lineColor");
  const colorLabel = el("label");
  colorLabel.append(say("tableDialog.color"), colorInput);

  const widthInput = el("input");
  widthInput.type = "number";
  widthInput.min = "0.25";
  widthInput.max = "12";
  widthInput.step = "0.25";
  widthInput.value = String(widthPx);
  const widthLabel = el("label");
  widthLabel.append(say("tableDialog.widthPx"), widthInput);

  const styleSelect = el("select");
  for (const s of STYLES) {
    const opt = el("option");
    opt.value = s;
    opt.textContent = borderLineName(s, true);
    if (s === styleName) opt.selected = true;
    styleSelect.appendChild(opt);
  }
  const styleLabel = el("label");
  styleLabel.append(say("tableDialog.style"), styleSelect);

  const preview = el("div", "cw-tbl-preview");
  const previewBox = el("div", "box");
  preview.appendChild(previewBox);
  const refreshPreview = (): void => {
    previewBox.style.border = `${Math.max(1, widthPx)}px ${cssBorderStyle(styleName)} ${color}`;
  };

  colorInput.addEventListener("input", () => {
    color = colorInput.value;
    borderSpecTouched = true;
    refreshPreview();
  });
  widthInput.addEventListener("change", () => {
    const v = Number(widthInput.value);
    if (Number.isFinite(v) && v > 0) widthPx = v;
    widthInput.value = String(widthPx);
    borderSpecTouched = true;
    refreshPreview();
  });
  styleSelect.addEventListener("change", () => {
    styleName = (styleSelect.value as BorderStyleName) || "single";
    borderSpecTouched = true;
    refreshPreview();
  });
  specRow.append(colorLabel, widthLabel, styleLabel, preview);
  refreshPreview();

  // Presets — apply immediately with the current spec.
  const presetRow = el("div", "cw-tbl-row");
  const allFlags: BorderEdgeFlags = { top: true, right: true, bottom: true, left: true, insideH: true, insideV: true };
  const presetBtn = (label: string, run: () => void, enabled = true): HTMLButtonElement => {
    const b = el("button", "cw-tbl-btn");
    b.textContent = label;
    b.disabled = !enabled;
    b.addEventListener("click", run);
    return b;
  };
  presetRow.append(
    presetBtn(say("tableDialog.all"), () => doBorders(spec(), allFlags)),
    presetBtn(say("tableDialog.outside"), () => doBorders(spec(), { top: true, right: true, bottom: true, left: true })),
    presetBtn(say("tableDialog.inside"), () => doBorders(spec(), { insideH: true, insideV: true }), init.multiCell),
    presetBtn(say("common.none"), () => doBorders(null, allFlags)),
  );

  // Individual edges.
  const edgeRow = el("div", "cw-tbl-row");
  const edgeBtn = (label: string, flag: BorderEdgeFlags, enabled = true): HTMLButtonElement =>
    presetBtn(label, () => doBorders(spec(), flag), enabled);
  edgeRow.append(
    edgeBtn(say("tableDialog.top"), { top: true }),
    edgeBtn(say("tableDialog.bottom"), { bottom: true }),
    edgeBtn(say("tableDialog.leftEdge"), { left: true }),
    edgeBtn(say("tableDialog.rightEdge"), { right: true }),
    edgeBtn(say("tableDialog.insideH"), { insideH: true }, init.multiCell),
    edgeBtn(say("tableDialog.insideV"), { insideV: true }, init.multiCell),
  );

  const hint = el("div", "cw-tbl-hint");
  hint.textContent = say("tableDialog.pickATargetToApplyNow");
  const applyToCap = el("div", "cw-tbl-caption");
  applyToCap.textContent = say("tableDialog.applyBordersTo");
  const edgesCap = el("div", "cw-tbl-caption");
  edgesCap.textContent = say("tableDialog.individualEdges");
  bSection.append(specRow, hint, applyToCap, presetRow, edgesCap, edgeRow);

  // ---- Shading section ----------------------------------------------------
  const sSection = el("div");
  const sTitle = el("div", "cw-tbl-section-title");
  sTitle.textContent = say("tableDialog.shading");
  const sRow = el("div", "cw-tbl-row");
  const fillInput = el("input");
  fillInput.type = "color";
  fillInput.className = "cw-tbl-swatch";
  fillInput.value = toHexColor(init.shading ?? "#ffffff");
  fillInput.addEventListener("input", () => { fillTouched = true; });
  const fillLabel = el("label");
  fillLabel.append(say("tableDialog.fill"), fillInput);
  const applyFill = presetBtn(say("tableDialog.applyFill"), () => doShading(fillInput.value));
  const noFill = presetBtn(say("tableDialog.noFill"), () => doShading(null));
  sRow.append(fillLabel, applyFill, noFill);
  sSection.append(sTitle, sRow);

  // ---- Table size section -------------------------------------------------
  // Width + alignment apply LIVE (like borders/shading): each change is its own
  // undo step. Width is offered as % of page or inches; "Full width" clears it.
  const zSection = el("div");
  const zTitle = el("div", "cw-tbl-section-title");
  zTitle.textContent = say("tableDialog.tableSize");

  const zRow = el("div", "cw-tbl-spec");
  const unitSelect = el("select");
  for (const [val, lbl] of [["full", say("tableDialog.fullWidth")], ["pct", say("tableDialog.ofPage")], ["in", lengthUnit() === "cm" ? say("tableDialog.centimetres") : say("tableDialog.inches")]] as const) {
    const o = el("option");
    o.value = val;
    o.textContent = lbl;
    unitSelect.appendChild(o);
  }
  const widthValInput = el("input");
  widthValInput.type = "number";
  widthValInput.min = "1";
  widthValInput.step = "any";

  unitSelect.value = init.tableWidth ? (init.tableWidth.type === "pct" ? "pct" : "in") : "full";
  if (!init.tableWidth) widthValInput.value = "";
  else if (init.tableWidth.type === "pct") widthValInput.value = String(Math.round(init.tableWidth.value));
  else widthValInput.value = formatUnit(init.tableWidth.value, lengthUnit());
  const syncWidthDisabled = (): void => {
    widthValInput.disabled = unitSelect.value === "full";
  };
  syncWidthDisabled();

  const applyWidth = (): void => {
    const u = unitSelect.value;
    if (u === "full") {
      cb.applyTableWidth(null);
      return;
    }
    const v = Number(widthValInput.value);
    if (!Number.isFinite(v) || v <= 0) return;
    if (u === "pct") cb.applyTableWidth({ type: "pct", value: Math.min(100, v) });
    else cb.applyTableWidth({ type: "px", value: unitToPx(v, lengthUnit()) });
  };
  unitSelect.addEventListener("change", () => {
    syncWidthDisabled();
    applyWidth();
  });
  widthValInput.addEventListener("change", applyWidth);
  const zWidthLabel = el("label");
  zWidthLabel.append(say("tableDialog.width"), widthValInput, unitSelect);
  zRow.append(zWidthLabel);

  const alignCap = el("div", "cw-tbl-caption");
  alignCap.textContent = say("tableDialog.alignment");
  const alignRow = el("div", "cw-tbl-row");
  let curAlign: "left" | "center" | "right" = init.tableAlign;
  const alignBtns: Partial<Record<"left" | "center" | "right", HTMLButtonElement>> = {};
  const refreshAlign = (): void => {
    for (const k of ["left", "center", "right"] as const) alignBtns[k]!.classList.toggle("active", k === curAlign);
  };
  const alignBtn = (label: string, a: "left" | "center" | "right"): HTMLButtonElement => {
    const b = presetBtn(label, () => {
      curAlign = a;
      refreshAlign();
      cb.applyTableAlign(a);
    });
    alignBtns[a] = b;
    return b;
  };
  alignRow.append(alignBtn(say("common.left"), "left"), alignBtn(say("common.center"), "center"), alignBtn(say("common.right"), "right"));
  refreshAlign();
  zSection.append(zTitle, zRow, alignCap, alignRow);

  // ---- Cell section (vAlign + text direction) — applies live ----------------
  const cSection = el("div");
  const cTitle = el("div", "cw-tbl-section-title");
  cTitle.textContent = say("tableDialog.cell");
  const vCap = el("div", "cw-tbl-caption");
  vCap.textContent = say("tableDialog.verticalAlignment");
  const vRow = el("div", "cw-tbl-row");
  let curVAlign: CellVAlign = init.vAlign;
  const vBtns: Partial<Record<CellVAlign, HTMLButtonElement>> = {};
  const refreshVAlign = (): void => {
    for (const k of ["top", "center", "bottom"] as const) vBtns[k]!.classList.toggle("active", k === curVAlign);
  };
  const vBtn = (label: string, a: CellVAlign): HTMLButtonElement => {
    const b = presetBtn(label, () => {
      curVAlign = a;
      refreshVAlign();
      cb.applyVAlign(a);
    });
    vBtns[a] = b;
    return b;
  };
  vRow.append(vBtn(say("common.top"), "top"), vBtn(say("tableDialog.center"), "center"), vBtn(say("common.bottom"), "bottom"));
  refreshVAlign();

  const dCap = el("div", "cw-tbl-caption");
  dCap.textContent = say("tableDialog.textDirection");
  const dRow = el("div", "cw-tbl-row");
  const dirSelect = el("select");
  for (const [val, lbl] of [["lrTb", say("tableDialog.horizontal")], ["tbRl", say("tableDialog.rotate90")], ["btLr", say("tableDialog.rotate270")]] as const) {
    const o = el("option");
    o.value = val;
    o.textContent = lbl;
    if (val === init.textDir) o.selected = true;
    dirSelect.appendChild(o);
  }
  dirSelect.addEventListener("change", () => cb.applyTextDir(dirSelect.value as CellTextDir));
  const dLabel = el("label");
  dLabel.append(say("tableDialog.direction"), dirSelect);
  dRow.append(dLabel);
  cSection.append(cTitle, vCap, vRow, dCap, dRow);

  // ---- Row section (height + cant-split + repeat-header) — applies live ------
  const rSection = el("div");
  const rTitle = el("div", "cw-tbl-section-title");
  rTitle.textContent = say("tableDialog.row");
  const hRow = el("div", "cw-tbl-spec");
  const heightRule = el("select");
  for (const [val, lbl] of [["none", say("tableDialog.auto")], ["atLeast", say("tableDialog.atLeast")], ["exact", say("tableDialog.exactly")]] as const) {
    const o = el("option");
    o.value = val;
    o.textContent = lbl;
    heightRule.appendChild(o);
  }
  heightRule.value = init.rowHeight ? init.rowHeight.rule : "none";
  const heightVal = el("input");
  heightVal.type = "number";
  heightVal.min = "1";
  heightVal.step = "1";
  heightVal.value = init.rowHeight ? String(Math.round(init.rowHeight.value)) : "";
  const syncHeightDisabled = (): void => {
    heightVal.disabled = heightRule.value === "none";
  };
  syncHeightDisabled();
  const applyRowHeight = (): void => {
    if (heightRule.value === "none") {
      cb.applyRowHeight(null);
      return;
    }
    const v = Number(heightVal.value);
    if (!Number.isFinite(v) || v <= 0) return;
    cb.applyRowHeight({ value: v, rule: heightRule.value as RowHeight["rule"] });
  };
  heightRule.addEventListener("change", () => {
    syncHeightDisabled();
    applyRowHeight();
  });
  heightVal.addEventListener("change", applyRowHeight);
  const hLabel = el("label");
  hLabel.append(say("tableDialog.heightPx"), heightVal, heightRule);
  hRow.append(hLabel);

  const flagRow = el("div", "cw-tbl-row");
  const flagCheck = (labelText: string, on: boolean, flag: "cantSplit" | "repeatHeader"): HTMLLabelElement => {
    const lab = el("label");
    const cbx = el("input");
    cbx.type = "checkbox";
    cbx.checked = on;
    cbx.addEventListener("change", () => cb.applyRowFlag(flag, cbx.checked));
    lab.append(cbx, labelText);
    return lab;
  };
  flagRow.append(
    flagCheck(say("tableDialog.keepRowTogether"), init.cantSplit, "cantSplit"),
    flagCheck(say("tableDialog.repeatAsHeaderRow"), init.repeatHeader, "repeatHeader"),
  );
  rSection.append(rTitle, hRow, flagRow);

  // ---- Table defaults (indent + table-level borders/shading/margins) ---------
  const dfSection = el("div");
  const dfTitle = el("div", "cw-tbl-section-title");
  dfTitle.textContent = say("tableDialog.tableDefaults");
  const indRow = el("div", "cw-tbl-spec");
  const indInput = el("input");
  indInput.type = "number";
  indInput.min = "0";
  indInput.step = "1";
  indInput.value = String(Math.round(init.tableIndentPx));
  indInput.addEventListener("change", () => {
    const v = Number(indInput.value);
    cb.applyTableIndent(Number.isFinite(v) && v > 0 ? v : 0);
  });
  const indLabel = el("label");
  indLabel.append(say("tableDialog.indentPx"), indInput);
  indRow.append(indLabel);

  const dbCap = el("div", "cw-tbl-caption");
  dbCap.textContent = init.hasTableDefaultBorders
    ? say("tableDialog.defaultBordersAllEdgesFromThe")
    : say("tableDialog.defaultBordersAllEdgesFromThe2");
  const dbRow = el("div", "cw-tbl-row");
  dbRow.append(
    presetBtn(say("common.apply"), () => cb.applyTableDefaultBorders(spec())),
    presetBtn(say("tableDialog.clear"), () => cb.applyTableDefaultBorders(null)),
  );

  const dsCap = el("div", "cw-tbl-caption");
  dsCap.textContent = say("tableDialog.defaultShading");
  const dsRow = el("div", "cw-tbl-row");
  const dsInput = el("input");
  dsInput.type = "color";
  dsInput.className = "cw-tbl-swatch";
  dsInput.value = toHexColor(init.tableDefaultShading ?? "#ffffff");
  const dsLabel = el("label");
  dsLabel.append(say("tableDialog.fill"), dsInput);
  dsRow.append(
    dsLabel,
    presetBtn(say("common.apply"), () => cb.applyTableDefaultShading(dsInput.value)),
    presetBtn(say("tableDialog.clear"), () => cb.applyTableDefaultShading(null)),
  );

  const dmCap = el("div", "cw-tbl-caption");
  dmCap.textContent = say("tableDialog.cellMarginsPx");
  const dmRow = el("div", "cw-tbl-spec");
  const m0 = init.tableDefaultCellMargin;
  const mkMargin = (lbl: string, v: number | undefined): HTMLInputElement => {
    const input = el("input");
    input.type = "number";
    input.min = "0";
    input.step = "1";
    input.value = v === undefined ? "" : String(Math.round(v));
    const label = el("label");
    label.append(lbl, input);
    dmRow.appendChild(label);
    return input;
  };
  const mTop = mkMargin(say("tableDialog.letterTop"), m0?.top);
  const mRight = mkMargin(say("tableDialog.letterRight"), m0?.right);
  const mBottom = mkMargin(say("tableDialog.letterBottom"), m0?.bottom);
  const mLeft = mkMargin(say("tableDialog.letterLeft"), m0?.left);
  const applyMargins = (): void => {
    const num = (i: HTMLInputElement): number => {
      const v = Number(i.value);
      return Number.isFinite(v) && v >= 0 ? v : 0;
    };
    cb.applyTableDefaultCellMargin({ top: num(mTop), right: num(mRight), bottom: num(mBottom), left: num(mLeft) });
  };
  for (const i of [mTop, mRight, mBottom, mLeft]) i.addEventListener("change", applyMargins);
  const dmBtnRow = el("div", "cw-tbl-row");
  dmBtnRow.append(presetBtn(say("tableDialog.clearMargins"), () => cb.applyTableDefaultCellMargin(null)));
  dfSection.append(dfTitle, indRow, dbCap, dbRow, dsCap, dsRow, dmCap, dmRow, dmBtnRow);

  body.append(bSection, sSection, zSection, cSection, rSection, dfSection);

  // Footer
  const doneBtn = el("button", "cw-tbl-btn primary");
  doneBtn.textContent = say("common.done");
  foot.append(doneBtn);

  const handle: TablePropertiesHandle = { close: shell.close };
  // Done commits spec/fill the user adjusted but didn't apply via a preset — so
  // "set Width=5 → Done" borders the selection (All) at 5px, as expected. If they
  // already clicked a preset/edge (live), Done just closes without re-applying.
  doneBtn.addEventListener("click", () => {
    if (borderSpecTouched && !bordersApplied) doBorders(spec(), allFlags);
    if (fillTouched && !shadingApplied) doShading(fillInput.value);
    handle.close();
  });
  return handle;
}

/** Native <input type=color> needs a #rrggbb value; coerce loose CSS colors. */
function toHexColor(c: string): string {
  if (/^#[0-9a-fA-F]{6}$/.test(c)) return c.toLowerCase();
  if (/^#[0-9a-fA-F]{3}$/.test(c)) {
    const r = c[1]!, g = c[2]!, b = c[3]!;
    return `#${r}${r}${g}${g}${b}${b}`.toLowerCase();
  }
  return "#000000";
}
