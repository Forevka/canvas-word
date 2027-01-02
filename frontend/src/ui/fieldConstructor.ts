// Field constructor — a modal to insert or edit a built-in field (PAGE, NUMPAGES,
// DATE, TIME, IF). The left column picks the field type + its arguments/switches;
// the right column shows a live preview of the result. On Apply, the caller turns
// the FieldSpec into ops (insertFieldCmd / editFieldCmd). Pure presentation.

import type { CharStyle, FieldSpec, IfOp, PageNumFmt, Run } from "@cw/shared";
import { evaluateIf, formatFieldDate, mergeFieldLabel } from "@cw/shared";
import { isReference } from "../features";
import { dateExample, dateForms, ownLocale } from "./dateForms";
import { createDialogShell } from "./dialogShell";
import type { SurfaceManager } from "./surfaceManager";
import { say } from "../texts/en/fields";

export interface FieldConstructorOptions {
  /** The owning editor's surface manager. */
  surfaces: SurfaceManager;
  /** Pre-fill for editing an existing field; omit to insert a new one. */
  initial?: ConstructedSpec;
  /** Bookmark names in the document — the targets a REF/PAGEREF can point at. When
   *  empty, the cross-reference types are offered but explain that none exist yet. */
  bookmarks?: string[];
  /** Base run style for the result preview (and IF result text). */
  baseStyle: CharStyle;
  /** "now" for the DATE/TIME preview. */
  now?: Date;
  /** The first heading of each level (index 0: Heading 1), for the preview of a chapter's name. */
  headings?: readonly (string | undefined)[];
  /** Whether to offer cross-references. Default true. */
  references?: boolean;
  onApply: (spec: FieldSpec) => void;
  /** Paint the result preview into `host` in the document's real font (via a child
   *  document) instead of plain text. Reuses `host` across refreshes. */
  renderResult?: (host: HTMLElement, runs: Run[]) => void;
  /** Called when the dialog closes — tear down the child document. */
  onClose?: () => void;
}

export interface FieldConstructorHandle {
  close(): void;
}

/** Captions and what refers to them have dialogs of their own (referenceDialogs.ts). */
export type ConstructedSpec = Exclude<FieldSpec, { type: "SEQ" | "NOTEREF" }>;
type FieldType = ConstructedSpec["type"];

const TYPES: { value: FieldType; label: string }[] = [
  { value: "PAGE", get label() { return say("fields.pageNumber"); } },
  { value: "NUMPAGES", get label() { return say("fields.numberOfPages"); } },
  { value: "STYLEREF", get label() { return say("fields.chapterName"); } },
  { value: "DATE", get label() { return say("fields.todaysDate"); } },
  { value: "TIME", get label() { return say("fields.timeNow"); } },
  { value: "IF", get label() { return say("fields.textThatDependsOnACondition"); } },
  { value: "REF", get label() { return say("fields.crossReferenceTheText"); } },
  { value: "PAGEREF", get label() { return say("fields.crossReferenceThePage"); } },
];
export const NUM_FMTS: { value: PageNumFmt; label: string }[] = [
  { value: "arabic", label: "1, 2, 3" },
  { value: "roman", label: "i, ii, iii" },
  { value: "Roman", label: "I, II, III" },
  { value: "alpha", label: "a, b, c" },
  { value: "Alpha", label: "A, B, C" },
];
const IF_OPS: IfOp[] = ["=", "<>", "<", ">", "<=", ">="];
const TIME_PRESETS = ["h:mm AM/PM", "HH:mm", "h:mm:ss AM/PM"];

const CSS = `
.cw-fc-backdrop{position:fixed;inset:0;z-index:1100;background:rgba(20,22,26,.38);display:flex;align-items:center;justify-content:center;}
.cw-fc-modal{width:min(720px,94vw);max-height:88vh;display:flex;flex-direction:column;background:#fff;border-radius:10px;
  box-shadow:0 18px 56px rgba(0,0,0,.34);font:13px/1.5 Arial,sans-serif;color:#202124;overflow:hidden;}
.cw-fc-head{display:flex;align-items:center;gap:10px;padding:13px 16px;border-bottom:1px solid #e6e8eb;}
.cw-fc-head h2{margin:0;font-size:15px;font-weight:600;flex:1 1 auto;}
.cw-fc-x{border:none;background:transparent;font-size:20px;line-height:1;color:#5f6368;cursor:pointer;width:28px;height:28px;border-radius:6px;}
.cw-fc-x:hover{background:#e8eaed;}
.cw-fc-body{display:flex;min-height:0;flex:1 1 auto;}
.cw-fc-left{flex:1 1 auto;padding:14px 16px;overflow:auto;display:flex;flex-direction:column;gap:12px;}
.cw-fc-right{flex:0 0 240px;border-left:1px solid #e6e8eb;background:#fbfbfc;padding:14px 16px;display:flex;flex-direction:column;gap:8px;}
.cw-fc-field{display:flex;flex-direction:column;gap:4px;}
.cw-fc-field label{font-size:11px;text-transform:uppercase;letter-spacing:.05em;color:#80868b;}
.cw-fc-field input,.cw-fc-field select{height:30px;border:1px solid #d0d4d9;border-radius:6px;padding:0 8px;font:13px Arial,sans-serif;}
.cw-fc-row{display:flex;gap:8px;}.cw-fc-row>*{flex:1 1 auto;}
.cw-fc-presets{display:flex;flex-wrap:wrap;gap:6px;}
.cw-fc-chip{border:1px solid #d0d4d9;border-radius:14px;background:#fff;cursor:pointer;font-size:11px;padding:3px 9px;color:#3c4043;}
.cw-fc-chip:hover{background:#f1f3f4;}
.cw-fc-prev-title{font-size:11px;text-transform:uppercase;letter-spacing:.05em;color:#80868b;}
.cw-fc-prev{border:1px solid #dadce0;border-radius:8px;padding:10px 12px;background:#fff;min-height:48px;font-size:14px;word-break:break-word;}
.cw-fc-note{font-size:11px;color:#9aa0a6;}
.cw-fc-foot{display:flex;align-items:center;gap:8px;padding:11px 16px;border-top:1px solid #e6e8eb;}
.cw-fc-foot .spacer{flex:1 1 auto;}
.cw-fc-btn{height:30px;padding:0 14px;border:1px solid #d0d4d9;border-radius:6px;background:#fff;cursor:pointer;font-size:13px;color:#3c4043;}
.cw-fc-btn:hover{background:#f1f3f4;}
.cw-fc-btn.primary{border-color:#1a73e8;background:#1a73e8;color:#fff;}
.cw-fc-btn.primary:hover{background:#1864cc;}
.cw-fc-btn:disabled{opacity:.5;cursor:not-allowed;}
.cw-fc-btn.primary:disabled:hover{background:#1a73e8;}
@media (max-width:560px){.cw-fc-body{flex-direction:column;overflow:auto;}.cw-fc-left{overflow:visible;}
  .cw-fc-right{flex:none;border-left:0;border-top:1px solid #e6e8eb;}}`;

const el = <K extends keyof HTMLElementTagNameMap>(tag: K, cls?: string, text?: string): HTMLElementTagNameMap[K] => {
  const e = document.createElement(tag);
  if (cls) e.className = cls;
  if (text !== undefined) e.textContent = text;
  return e;
};

const labelled = (label: string, control: HTMLElement): HTMLElement => {
  const wrap = el("div", "cw-fc-field");
  wrap.append(el("label", undefined, label), control);
  wrap.querySelector("input, select, textarea")?.setAttribute("aria-label", label);
  return wrap;
};

const option = (value: string, label: string): HTMLOptionElement => {
  const o = el("option");
  o.value = value;
  o.textContent = label;
  return o;
};

export function showFieldConstructor(opts: FieldConstructorOptions): FieldConstructorHandle {
  const now = opts.now ?? new Date();
  const editing = opts.initial !== undefined;

  const shell = createDialogShell({
    surfaces: opts.surfaces,
    prefix: "cw-fc",
    cssId: "cw-fc-styles",
    css: CSS,
    title: editing ? say("fields.editField") : say("fields.insertField"),
    ...(opts.onClose ? { onClose: opts.onClose } : {}), // tear down the child document
  });
  const { body, foot } = shell;
  const left = el("div", "cw-fc-left");
  const right = el("div", "cw-fc-right");

  // Type picker
  const typeSel = el("select");
  for (const t of TYPES) if (opts.references !== false || !isReference(t.value)) typeSel.append(option(t.value, t.label));
  typeSel.value = opts.initial?.type ?? "PAGE";
  left.append(labelled(say("fields.fieldType"), typeSel));

  const formHost = el("div", "cw-fc-field");
  left.append(formHost);

  const prevTitle = el("div", "cw-fc-prev-title", say("fields.preview"));
  const prev = el("div", "cw-fc-prev");
  const note = el("div", "cw-fc-note");
  right.append(prevTitle, prev, note);

  // --- per-type form builders. Each returns a readSpec() closure. -------------
  let readSpec: () => ConstructedSpec = () => ({ type: "PAGE" });

  const numFmtForm = (type: "PAGE" | "NUMPAGES"): (() => ConstructedSpec) => {
    const sel = el("select");
    if (type === "PAGE") sel.append(option("", say("fields.asSetInPageLayout")));
    for (const f of NUM_FMTS) sel.append(option(f.value, f.label));
    const init = opts.initial;
    sel.value = (init && (init.type === "PAGE" || init.type === "NUMPAGES") && init.numFmt) || (type === "PAGE" ? "" : "arabic");
    sel.addEventListener("change", refresh);
    formHost.append(labelled(say("fields.numberFormat"), sel));
    const ofSection = type === "NUMPAGES" && init?.type === "NUMPAGES" && init.ofSection ? { ofSection: true as const } : {};
    return () => ({ type, ...(sel.value ? { numFmt: sel.value as PageNumFmt } : {}), ...ofSection });
  };

  const chapterForm = (): (() => ConstructedSpec) => {
    const init = opts.initial?.type === "STYLEREF" ? opts.initial : undefined;
    const level = el("select");
    if (init?.style) level.append(option("0", init.style));
    for (let i = 1; i <= 9; i++) level.append(option(String(i), say("fields.heading", { level: i })));
    level.value = String(init?.level ?? 1);
    const show = el("select");
    show.append(option("", say("fields.itsName")), option("number", say("fields.itsNumber")));
    // What a Word file asks for stays, unless another is chosen.
    if (init?.show === "fullNumber" || init?.show === "relativeNumber") show.append(option(init.show, say("fields.itsFullNumber")));
    if (init?.show === "position") show.append(option(init.show, say("fields.aboveOrBelow")));
    show.value = init?.show ?? "";
    const which = el("select");
    which.append(option("", say("fields.theFirstOnThePage")), option("last", say("fields.theLastOnThePage")));
    which.value = init?.last ? "last" : "";
    for (const s of [level, show, which]) s.addEventListener("change", refresh);
    formHost.append(labelled(say("fields.chaptersStartWith"), level), labelled(say("fields.show"), show), labelled(say("fields.ifAPageHasSeveral"), which));
    return () => ({
      type: "STYLEREF", level: Number(level.value),
      ...(level.value === "0" ? { style: init!.style! } : {}),
      ...(show.value ? { show: show.value as NonNullable<Extract<FieldSpec, { type: "STYLEREF" }>["show"]> } : {}),
      ...(which.value ? { last: true as const } : {}),
    });
  };

  const dateForm = (type: "DATE" | "TIME"): (() => ConstructedSpec) => {
    const input = el("input");
    input.type = "text";
    const init = opts.initial;
    const dates = dateForms(ownLocale());
    input.value = (init && (init.type === "DATE" || init.type === "TIME") && init.format) || (type === "DATE" ? dates[0]! : "h:mm AM/PM");
    input.addEventListener("input", refresh);
    const presets = el("div", "cw-fc-presets");
    for (const p of type === "DATE" ? dates : TIME_PRESETS) {
      const chip = el("button", "cw-fc-chip", dateExample(p, ownLocale(), now));
      chip.type = "button";
      chip.addEventListener("click", () => { input.value = p; refresh(); });
      presets.append(chip);
    }
    formHost.append(labelled(type === "DATE" ? say("fields.writtenAs") : say("fields.writtenAs2"), input), presets);
    return () => ({ type, format: input.value });
  };

  const ifForm = (): (() => ConstructedSpec) => {
    const a = el("input"); a.type = "text"; a.placeholder = say("fields.forExample");
    const opSel = el("select");
    for (const o of IF_OPS) opSel.append(option(o, o));
    const b = el("input"); b.type = "text"; b.placeholder = say("fields.forExample");
    const t = el("input"); t.type = "text"; t.placeholder = say("fields.shownWhenTrue");
    const f = el("input"); f.type = "text"; f.placeholder = say("fields.shownWhenFalse");
    const init = opts.initial;
    if (init?.type === "IF") {
      a.value = init.operandA; opSel.value = init.op; b.value = init.operandB;
      t.value = init.trueRuns.map((r) => r.text).join("");
      f.value = init.falseRuns.map((r) => r.text).join("");
    }
    for (const inp of [a, opSel, b, t, f]) inp.addEventListener("input", refresh), inp.addEventListener("change", refresh);
    const cmp = el("div", "cw-fc-row");
    cmp.append(labelled(say("fields.if"), a), labelled(say("fields.is"), opSel), labelled(say("fields.than"), b));
    formHost.append(cmp, labelled(say("fields.thenShow"), t), labelled(say("fields.otherwiseShow"), f));
    return () => ({
      type: "IF", operandA: a.value, op: opSel.value as IfOp, operandB: b.value,
      trueRuns: [{ text: t.value, style: { ...opts.baseStyle } }],
      falseRuns: [{ text: f.value, style: { ...opts.baseStyle } }],
    });
  };

  const refForm = (type: "REF" | "PAGEREF"): (() => ConstructedSpec) => {
    const bookmarks = opts.bookmarks ?? [];
    const sel = el("select");
    for (const b of bookmarks) sel.append(option(b, b));
    const init = opts.initial;
    const prior = init && (init.type === "REF" || init.type === "PAGEREF") ? init.bookmark : undefined;
    if (prior !== undefined && bookmarks.includes(prior)) sel.value = prior;
    else if (prior !== undefined) {
      // The field's target was deleted, renamed, or never resolved. Leaving the
      // <select> on whatever sorts first would silently retarget the field on Apply,
      // so surface the miss as a selected placeholder with an empty value — Apply
      // stays disabled (the no-target check in refresh) until a real bookmark is chosen.
      const missing = option("", prior === "" ? say("fields.text") : say("fields.missing", { name: prior }));
      sel.prepend(missing);
      sel.value = "";
    }
    sel.disabled = bookmarks.length === 0;
    sel.addEventListener("change", refresh);
    formHost.append(labelled(say("fields.bookmark"), sel));
    if (bookmarks.length === 0) {
      const hint = el("div", "cw-fc-note", say("fields.noBookmarksInThisDocumentYet"));
      formHost.append(hint);
    }
    return () => ({ type, bookmark: sel.value });
  };

  function rebuildForm(): void {
    formHost.replaceChildren();
    const type = typeSel.value as FieldType;
    readSpec =
      type === "PAGE" || type === "NUMPAGES" ? numFmtForm(type)
      : type === "STYLEREF" ? chapterForm()
      : type === "DATE" || type === "TIME" ? dateForm(type)
      : type === "REF" || type === "PAGEREF" ? refForm(type)
      : ifForm();
    refresh();
  }

  // The field result as styled runs. PAGE/NUMPAGES use sample values (the dialog
  // has no pagination context); DATE/TIME/IF are materialized from the spec.
  const resultRuns = (spec: ConstructedSpec): Run[] => {
    switch (spec.type) {
      case "PAGE":
        return [{ text: "1", style: { ...opts.baseStyle } }];
      case "NUMPAGES":
        return [{ text: "12", style: { ...opts.baseStyle } }];
      case "STYLEREF":
        return [{ text: spec.show ? "1" : opts.headings?.[spec.level - 1] || say("fields.nameOfTheChapter"), style: { ...opts.baseStyle } }];
      case "DATE":
      case "TIME":
        return [{ text: formatFieldDate(now, spec.format, ownLocale()) || say("fields.text2"), style: { ...opts.baseStyle } }];
      case "REF":
        return [{ text: spec.bookmark || say("fields.text3"), style: { ...opts.baseStyle } }];
      case "PAGEREF":
        return [{ text: spec.bookmark ? "1" : say("fields.text3"), style: { ...opts.baseStyle } }];
      case "CITATION":
        return [];
      case "MERGEFIELD":
        return [{ text: mergeFieldLabel(spec.name), style: { ...opts.baseStyle } }];
      default: {
        const runs = evaluateIf(spec);
        return runs.length ? runs : [{ text: say("fields.text4"), style: { ...opts.baseStyle } }];
      }
    }
  };

  function refresh(): void {
    const spec = readSpec();
    const runs = resultRuns(spec);
    // renderResult reuses `prev` as its surface host — don't clear it between calls.
    if (opts.renderResult) opts.renderResult(prev, runs);
    else prev.textContent = runs.map((r) => r.text).join("") || say("fields.text4");
    note.textContent =
      spec.type === "PAGE" ? say("fields.eachPageShowsItsOwnNumber")
      : spec.type === "NUMPAGES" ? say("fields.alwaysTheNumberOfPagesThe")
      : spec.type === "STYLEREF" ? (spec.level > 0 && opts.headings && !opts.headings[spec.level - 1]
        ? say("fields.noTextHasTheStyleHeading", { level: spec.level })
        : say("fields.inAHeaderOrFooterEach"))
      : spec.type === "DATE" || spec.type === "TIME" ? say("fields.putInAsItIsNow")
      : spec.type === "REF" ? say("fields.showsTheBookmarkedTextUpdateField")
      : spec.type === "PAGEREF" ? say("fields.showsThePageOfTheBookmark")
      : say("fields.workedOutNowUpdateFieldWorks");
    // A cross-reference with no target bookmark can't be inserted.
    const noTarget = (spec.type === "REF" || spec.type === "PAGEREF") && spec.bookmark === "";
    apply.disabled = noTarget;
  }

  typeSel.addEventListener("change", rebuildForm);
  typeSel.disabled = editing; // editing keeps the field's type

  const spacer = el("div", "spacer");
  const cancel = el("button", "cw-fc-btn", say("common.cancel"));
  const apply = el("button", "cw-fc-btn primary", editing ? say("common.apply") : say("common.insert"));
  foot.append(spacer, cancel, apply);

  body.append(left, right);

  const handle: FieldConstructorHandle = { close: shell.close };
  cancel.addEventListener("click", shell.close);
  apply.addEventListener("click", () => { opts.onApply(readSpec()); shell.close(); });

  rebuildForm();
  return handle;
}
